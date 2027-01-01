import { Boat } from '../ui/parts.jsx';

export default function Waiting({ title, text, onSignOut }) {
  return (
    <div style={{ position: 'absolute', inset: 0, display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', gap: 14, padding: 28, boxSizing: 'border-box', textAlign: 'center' }}>
      <div style={{ transform: 'scale(2)', marginBottom: 14 }}><Boat /></div>
      <h1 style={{ margin: 0, fontSize: 34, fontWeight: 800 }} aria-live="polite">{title}</h1>
      {text && <p style={{ margin: 0, fontSize: 17, fontWeight: 600, overflowWrap: 'anywhere' }}>{text}</p>}
      {onSignOut && <button type="button" className="button" onClick={onSignOut}>Sign out</button>}
    </div>
  );
}
