import { useTheme } from '../themes/index.js';

export default function SignIn({ onSignIn, onDemo, demo, error }) {
  const { scenes, words } = useTheme();
  return (
    <scenes.SignIn>
      <h1 className="big-title">{words.signIn[0]}<br />{words.signIn[1]}</h1>
      <p style={{ fontSize: 17, fontWeight: 600 }}>{demo ? 'Preview with made-up data. No Google account is used.' : 'Only invited Google accounts can open this.'}</p>
      {error && <p role="alert" style={{ margin: '0 0 12px', fontSize: 16, fontWeight: 800, color: 'var(--danger-text)' }}>{error}</p>}
      <button type="button" className="button" style={{ height: 56, fontSize: 20 }} onClick={onSignIn}>{demo ? 'Open the demo' : 'Sign in with Google'}</button>
      {onDemo && <button type="button" className="button quiet" style={{ marginTop: 10 }} onClick={onDemo}>Try the demo</button>}
    </scenes.SignIn>
  );
}
