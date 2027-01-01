// A road across the map, with a milestone for each day.
import { Moment } from '../../../ui/parts.jsx';
import { INK, Tower } from './art.jsx';

const LANE = 32;
// the road bends a little one way, then the other, so the pieces join up
function road(height, bend) {
  const a = LANE + bend * 5, b = LANE - bend * 5;
  return `M${a} -1V0C${a} ${height / 2} ${b} ${height / 2} ${b} ${height}V${height + 1}`;
}
const Road = ({ d }) => <><path d={d} stroke={INK} strokeWidth="29" /><path d={d} stroke="#E9D6A8" strokeWidth="26" /></>;

export function DaySign({ name, first, bend, delay }) {
  return (
    <div className="day" style={{ animationDelay: delay }}>
      <svg width="64" height="50" fill="none" aria-hidden="true">
        {first && <Road d={`M${LANE} -900C${LANE + 14} -600 ${LANE - 14} -300 ${LANE + bend * 5} 1`} />}
        <Road d={road(50, bend)} />
      </svg>
      <div className="milestone">
        <svg viewBox="0 0 100 38" preserveAspectRatio="none" aria-hidden="true"><path d="M2 37V14Q4 4 16 3L50 1.5 84 3Q96 4 98 14V37Z" fill="#E3D5B2" stroke={INK} strokeWidth="1.6" vectorEffect="non-scaling-stroke" /></svg>
        <h2>{name}</h2>
      </div>
    </div>
  );
}

export function Entry({ inward, bend, delay, children }) {
  return (
    <div className="step" style={{ animationDelay: delay }}>
      <svg width="76" height="68" fill="none" aria-hidden="true">
        <Road d={road(68, bend)} />
        <path d={`M${LANE - 8 + bend * 4} 12q4 -3 8 0M${LANE + 2 - bend * 4} 56q4 -3 8 0`} stroke="#A08456" strokeWidth="1.5" />
        <path d={`M${LANE + 4} 34H76`} stroke={INK} strokeWidth="1.8" strokeDasharray="5 4" />
        <circle cx={LANE} cy="34" r="6.5" fill={inward ? '#1F5A34' : '#8E2A22'} stroke={INK} strokeWidth="1.6" />
      </svg>
      <div className="step-card">{children}</div>
    </div>
  );
}

export function HistoryEnd({ bend }) {
  return (
    <div className="road-end">
      <svg width="110" height="104" fill="none" aria-hidden="true">
        <Road d={`M${LANE - bend * 5} -1V40`} />
        <g transform={`translate(${LANE + 8} 92)`}><Tower width={34} height={58} flag /></g>
      </svg>
      <p><strong>End of the road.</strong><br />That is every entry here.</p>
      <Moment name="statement-read" />
    </div>
  );
}
