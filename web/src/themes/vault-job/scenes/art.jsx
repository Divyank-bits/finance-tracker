// The vault's own building blocks: its pictures, the number dial and the worn stamp.
import { Picture } from '../../../ui/parts.jsx';
import { useTheme } from '../../index.js';

/** One of the theme's pictures, by name. */
export const Art = ({ name, ...props }) => <Picture src={useTheme().picture(name)} label={name} aria-hidden="true" {...props} />;

export const Back = ({ onClick }) => (
  <button type="button" onClick={onClick} aria-label="Back"><svg width="13" height="22" viewBox="0 0 14 22" fill="none" stroke="currentColor" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M11 2L2 11l9 9" /></svg></button>
);

const LINES = Array.from({ length: 50 }, (_, i) => <path key={i} d={`M0 ${i % 5 ? -66 : -62}V-74`} strokeWidth={i % 5 ? 1.1 : 2} transform={`rotate(${i * 7.2})`} />);

/** The dial of the lock. `turn` is in degrees; its numbers are real text on top of our picture. */
export const Dial = ({ size, turn = 0, className = '' }) => (
  <div className={`dial ${className}`} style={{ width: size, height: size }} aria-hidden="true">
    <Art name="dial" />
    <svg viewBox="-100 -100 200 200">
      <g className="dial-face" style={{ rotate: `${turn}deg` }} stroke="#F6EAD0">
        {LINES}
        {Array.from({ length: 10 }, (_, i) => <text key={i} y="-50" transform={`rotate(${i * 36})`} stroke="none" fontSize={size < 150 ? 13 : 9}>{i * 10}</text>)}
      </g>
      <path d="M0 -76l-6 -12h12z" fill="#E3262C" stroke="#100E0F" />
    </svg>
  </div>
);
