// Walking down the main street, one day after another, to the pond at its end.
import { useContext, useLayoutEffect, useRef, useState } from 'react';
import { Moment, Stage } from '../../../ui/parts.jsx';
import { Ripples, Sign } from './art.jsx';

const LANE = 42, EDGES = [['#8E8268', 54], ['#C9BC9C', 50], ['#DDBE8C', 40]];
const SIGNS = ['red', 'blue', 'gold', 'green'];

// the street bends a little one way, then the other, so the pieces join up
function street(height, bend) {
  const a = LANE + bend * 6, b = LANE - bend * 6;
  return `M${a} -1V0C${a} ${height / 2} ${b} ${height / 2} ${b} ${height}V${height + 1}`;
}
const Street = ({ d }) => EDGES.map(([colour, width]) => <path key={colour} d={d} stroke={colour} strokeWidth={width} />);

/** From the street in the picture at the top down to the first day. */
function FirstBend({ bend }) {
  const spot = useRef(null);
  const { wide, mainWidth } = useContext(Stage);
  const [from, setFrom] = useState(null);
  useLayoutEffect(() => {
    const ground = spot.current.closest('.ground').getBoundingClientRect(), here = spot.current.getBoundingClientRect();
    const scale = ground.width / (wide ? mainWidth : 390);
    setFrom([(ground.left + ground.width / 2 - here.left) / scale, (ground.top - here.top) / scale]);
  }, [wide, mainWidth]);
  const x = LANE + bend * 6;
  return (
    <svg ref={spot} width="1" height="1" fill="none" aria-hidden="true" className="first-bend">
      {from && <Street d={`M${from[0]} ${from[1] - 6}C${from[0]} ${from[1] + 70} ${x} ${from[1] + 40} ${x} ${from[1] + Math.min(190, -from[1])}V1`} />}
    </svg>
  );
}

export function DaySign({ name, first, bend, delay }) {
  return (
    <div className="day" style={{ animationDelay: delay }}>
      {first && <FirstBend bend={bend} />}
      <svg width="100" height="50" fill="none" aria-hidden="true"><Street d={street(50, bend)} /></svg>
      <Sign colour={SIGNS[name.length % 4]} roof={15} post={12} className="day-sign"><h2>{name}</h2></Sign>
    </div>
  );
}

export function Entry({ inward, bend, delay, children }) {
  return (
    <div className="step" style={{ animationDelay: delay }}>
      <svg width="100" height="68" fill="none" aria-hidden="true">
        <Street d={street(68, bend)} />
        <path d="M56 34H96" stroke="#C9BC9C" strokeWidth="12" />
        <path d="M54 34H96" stroke="#DDBE8C" strokeWidth="8" />
        <ellipse cx={34 + bend * 5} cy="12" rx="5" ry="2.4" fill="#C4A06C" />
        <ellipse cx={50 - bend * 4} cy="56" rx="4" ry="2.2" fill="#C4A06C" />
        <circle cx={LANE} cy="34" r="7" fill={inward ? '#2F7A4F' : '#A33420'} stroke="#FBF0D5" strokeWidth="2.5" />
      </svg>
      <div className="step-card">{children}</div>
    </div>
  );
}

export function HistoryEnd({ bend }) {
  return (
    <div className="street-end">
      <svg width="220" height="110" fill="none" aria-hidden="true">
        <Street d={`M${LANE - bend * 6} -1C${LANE - bend * 6} 20 ${LANE + 24} 20 ${LANE + 24} 60`} />
        <ellipse cx="92" cy="72" rx="88" ry="32" fill="#8E8268" />
        <ellipse cx="92" cy="70" rx="82" ry="27" fill="var(--water)" />
        <Ripples x={24} y={48} width={130} height={46} count={7} seed={4} />
      </svg>
      <Moment name="statement-read" />
      <p><strong>End of the street.</strong><br />That is every entry here.</p>
    </div>
  );
}
