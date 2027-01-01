// a fish that jumps now and then; place it over water
export const Fish = ({ style, wait = -4 }) => (
  <span className="fish" aria-hidden="true" style={style}>
    <span className="fish-splash" style={{ left: -6, animationDelay: `${wait}s` }} />
    <span className="fish-splash landing" style={{ left: 38, animationDelay: `${wait}s` }} />
    <svg className="fish-body" width="26" height="16" viewBox="0 0 26 16" style={{ animationDelay: `${wait}s` }}>
      <path d="M8 8L1 2v12z" fill="#D8402B" />
      <ellipse cx="15" cy="8" rx="10" ry="6" fill="#FF8A5C" stroke="#17205C" strokeWidth="1.2" />
      <circle cx="20" cy="6.5" r="1.5" fill="#17205C" />
    </svg>
  </span>
);

export const Boat = ({ style }) => (
  <svg width="34" height="26" viewBox="0 0 34 26" aria-hidden="true" style={{ display: 'block', animation: 'rock 1.4s ease-in-out infinite alternate', ...style }}>
    <path d="M2 13H32L25 24H9Z" fill="#fff" stroke="#17205C" strokeWidth="1.5" />
    <path d="M17 1L26 13H8Z" fill="#FFD9D2" />
    <path d="M17 1V13" stroke="#D8402B" strokeWidth="1.5" />
  </svg>
);

export const House = ({ x, y, roof = '#D8402B' }) => (
  <g transform={`translate(${x} ${y})`}>
    <rect width="30" height="20" fill="#FFF6DC" />
    <rect x="11" y="7" width="9" height="13" fill="#17205C" />
    <path d="M-5 1L15 -15L35 1Z" fill={roof} stroke={roof} strokeWidth="3" />
  </g>
);

export const Tree = ({ x, y, scale = 1, delay = 0 }) => (
  <g transform={`translate(${x} ${y}) scale(${scale})`}>
    <path d="M0 0V-12" stroke="#7A3E16" strokeWidth="5" />
    <g style={{ transformOrigin: '0 0', animation: `sway 3.4s ${delay}s ease-in-out infinite alternate` }}>
      <circle cx="0" cy="-26" r="17" fill="#1F6B3A" />
      <circle cx="-6" cy="-31" r="6" fill="#3C9152" />
    </g>
  </g>
);
