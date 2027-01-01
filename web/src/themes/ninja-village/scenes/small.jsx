import { useContext } from 'react';
import { rupees } from '../../../data/calc.js';
import Stack from '../../../reactbits/Stack.jsx';
import { Stage } from '../../../ui/parts.jsx';
import { SloshGauge } from '../../../ui/widgets.jsx';
import { useTheme } from '../../index.js';

const WOODS = [['#C98F57', '#A66C38'], ['#B67C4B', '#8F5C31'], ['#9A6238', '#74451F']];

/** A wooden tag with one card's name and what it has spent. */
function Tag({ name, spent, index }) {
  const [wood, grain] = WOODS[index % WOODS.length];
  return (
    <div className="tag">
      <svg viewBox="0 0 260 150" preserveAspectRatio="none" aria-hidden="true">
        <path d="M2 24L42 2H218L258 24V148H2Z" fill={wood} stroke="#4A2A16" strokeWidth="2.6" strokeLinejoin="round" />
        <path d="M10 54q80 -6 140 0M10 88q90 -6 150 0M10 124q70 -6 130 0" stroke={grain} strokeWidth="2" fill="none" />
        <rect x="11" y="33" width="238" height="106" rx="3" fill="#FBF0D5" stroke={grain} strokeWidth="1.6" />
        <circle cx="130" cy="17" r="5" fill="#4A2A16" />
      </svg>
      <span>{name}</span>
      <b>{rupees(spent)}</b>
    </div>
  );
}

/** On a phone the tags are a stack to swipe; with more room they hang side by side. */
export function CardRack({ cards, top, onPick }) {
  const { wide } = useContext(Stage);
  if (wide) {
    return (
      <div className="tag-rail">
        {cards.map((card, i) => <button key={card.id} type="button" aria-pressed={i === top} onClick={() => onPick(i)}><Tag {...card} index={i} /></button>)}
      </div>
    );
  }
  return (
    <div className="tag-stack">
      <Stack layout="fan" visible={3} spread={0.35} tilt={16} radius={4} sendToBackOnClick onChange={onPick} cards={cards.map((card, i) => <Tag key={card.id} {...card} index={i} />)} />
    </div>
  );
}

/** A travel chest. The scrolls drop in while a file is held over it or read. */
export const ImportPicture = ({ open, files }) => (
  <svg width="200" height="150" viewBox="0 0 200 150" aria-hidden="true" style={{ overflow: 'visible' }}>
    <g style={{ transform: open ? 'translateY(34px)' : 'none', transition: 'transform .35s ease-in' }}>
      {files.slice(0, 2).map((name, i) => {
        const x = files.length > 1 ? 50 + i * 54 : 74, y = files.length > 1 ? 14 - i * 8 : 6;
        return (
          <g key={name}>
            <rect x={x} y={y} width="48" height="76" fill="#FBF0D5" stroke="#B79560" strokeWidth="2" />
            <text x={x + 24} y={y + 26} textAnchor="middle" fontSize="13" fontWeight="700" fill="#2B1B12">{name.replace(/ .*/, '')}</text>
            <path d={`M${x + 8} ${y + 36}h32M${x + 8} ${y + 45}h24`} stroke="#A98F68" strokeWidth="2" />
            <rect x={x - 6} y={y - 6} width="60" height="11" rx="5" fill="#9A6238" stroke="#4A2A16" strokeWidth="2" />
          </g>
        );
      })}
    </g>
    <g transform="translate(36 58) scale(1.33)">
      <path d="M0 26h96v42H0Z" fill="#9A6238" stroke="#4A2A16" strokeWidth="2.4" />
      <path d="M0 26Q0 0 48 0t48 26Z" fill="#B67C4B" stroke="#4A2A16" strokeWidth="2.4" />
      <path d="M14 10v58M82 10v58" stroke="#D9A441" strokeWidth="7" />
      <rect x="38" y="20" width="20" height="18" rx="3" fill="#D9A441" stroke="#4A2A16" strokeWidth="2.2" />
      <path d="M48 26v6" stroke="#4A2A16" strokeWidth="3" />
    </g>
  </svg>
);

/** The budget is a water tower, like the ones on the village roofs. */
export function BudgetGauge({ value, onChange, label }) {
  const { colours } = useTheme();
  return (
    <div style={{ position: 'relative', width: 118, height: 174, flex: 'none' }}>
      <svg width="118" height="174" aria-hidden="true" style={{ position: 'absolute', inset: 0 }}>
        <path d="M22 130l-7 42M96 130l7 42M18 152h82" stroke="#4C4434" strokeWidth="6" />
      </svg>
      <div style={{ position: 'absolute', left: 8, top: 24, border: '3px solid #4C4434', background: '#DCD6C4' }}>
        <SloshGauge value={value} onChange={onChange} interactive width={96} height={106} radius={0} ticks={4} showValue={false} liquidColor={colours.water} glassColor="#EDE7D6" splash={0.5} aria-label={label} />
      </div>
      <svg width="118" height="30" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0 }}>
        <path d="M2 27Q59 -20 116 27Z" fill="#47779B" stroke="#274A66" strokeWidth="2.6" strokeLinejoin="round" />
      </svg>
    </div>
  );
}

export const AccountLevel = ({ paise }) => <strong style={{ marginLeft: 'auto', fontSize: 17 }}>{rupees(paise)}</strong>;

/** The status beside a loan already says enough here. */
export const LoanMark = () => null;
