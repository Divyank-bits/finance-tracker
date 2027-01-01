import { useTheme } from '../themes/index.js';

export default function Waiting({ title, text, onSignOut }) {
  const { scenes } = useTheme();
  return (
    <scenes.Waiting>
      <h1 className="big-title small" aria-live="polite">{title}</h1>
      {text && <p style={{ margin: 0, fontSize: 17, fontWeight: 600, overflowWrap: 'anywhere' }}>{text}</p>}
      {onSignOut && <button type="button" className="button" onClick={onSignOut}>Sign out</button>}
    </scenes.Waiting>
  );
}
