import { useContext } from 'react';
import { Boat, House, Stage, Tree } from '../ui/parts.jsx';

export default function SignIn({ onSignIn, demo, error }) {
  const { wide, width, height } = useContext(Stage);
  // on a wide window the river stands beside the words
  const zoom = wide ? Math.min(height / 520, (width * 0.5) / 390) : 1;
  return (
    <div style={{ position: 'absolute', inset: 0, display: wide ? 'flex' : 'block', alignItems: 'center' }}>
      <div style={{ position: wide ? 'relative' : 'static', width: wide ? 390 : undefined, height: wide ? 520 : undefined, flex: 'none', zoom }}>
      <svg width="390" height="520" viewBox="0 0 390 520" fill="none" strokeLinecap="round" aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0 }}>
        <path d="M250 -20C250 90 120 130 140 240C160 350 320 360 300 540" stroke="#FFE7A6" strokeWidth="92" />
        <path d="M250 -20C250 90 120 130 140 240C160 350 320 360 300 540" stroke="#1A4FC4" strokeWidth="76" />
        <path d="M250 -20C250 90 120 130 140 240C160 350 320 360 300 540" stroke="#9CC3FF" strokeWidth="3" strokeDasharray="16 44" style={{ animation: 'flow 2.2s linear infinite' }} />
        <House x={50} y={190} />
        <House x={270} y={240} roof="#B8327A" />
        <Tree x={320} y={130} delay={0.4} />
        <Tree x={90} y={350} scale={1.3} delay={1} />
      </svg>
      <div style={{ position: 'absolute', left: 124, top: 232 }}><Boat /></div>
      </div>
      <div className="signin">
        <h1 style={{ margin: 0, fontSize: 46, fontWeight: 800, lineHeight: 1 }}>Your money,<br />as a river.</h1>
        <p style={{ fontSize: 17, fontWeight: 600 }}>{demo ? 'Preview with made-up data. No Google account is used.' : 'Only invited Google accounts can open this.'}</p>
        {error && <p role="alert" style={{ margin: '0 0 12px', fontSize: 16, fontWeight: 800, color: '#8E1B14' }}>{error}</p>}
        <button type="button" className="button" style={{ height: 56, fontSize: 20 }} onClick={onSignIn}>Sign in with Google</button>
      </div>
    </div>
  );
}
