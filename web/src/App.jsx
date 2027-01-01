import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import { openCloud } from './data/cloud.js';
import { dateString } from './data/calc.js';
import { configured, signInWithGoogle, signOutAndClear, watchUser } from './data/firebase.js';
import { sampleData } from './data/sample.js';
import { createStore } from './data/store.js';
import { useTheme } from './themes/index.js';
import { BottomNav, Moment, SideNav, Stage, useStageSize } from './ui/parts.jsx';
import { Toast } from './ui/widgets.jsx';
import Add from './screens/Add.jsx';
import Cards from './screens/Cards.jsx';
import Categories from './screens/Categories.jsx';
import Charts from './screens/Charts.jsx';
import Copy from './screens/Copy.jsx';
import History from './screens/History.jsx';
import Home from './screens/Home.jsx';
import Import from './screens/Import.jsx';
import Settings from './screens/Settings.jsx';
import SignIn from './screens/SignIn.jsx';
import Summary from './screens/Summary.jsx';
import Waiting from './screens/Waiting.jsx';

const PAGES = { home: Home, history: History, add: Add, charts: Charts, settings: Settings, summary: Summary, import: Import, cards: Cards, categories: Categories, copy: Copy };
// pages opened from Settings keep Settings lit in the menu
const UNDER_SETTINGS = ['summary', 'import', 'cards', 'categories', 'copy'];

// ?demo runs on made-up data with no account; ?demo=empty starts with no entries.
const demo = new URLSearchParams(window.location.search).get('demo');
const useCloud = configured && demo === null;

// The demo is a fresh page load, so it never shares anything with a signed-in account.
function openDemo() {
  sessionStorage.setItem('river-signed-in', 'yes');
  window.location.assign('?demo');
}

// The page lives in the address (#history), so the phone's Back button works.
function useRoute() {
  const read = () => {
    const [page, id] = window.location.hash.slice(1).split('/');
    return { page: PAGES[page] ? page : 'home', id: id || null };
  };
  const [route, setRoute] = useState(read);
  useEffect(() => {
    const onChange = () => setRoute(read());
    window.addEventListener('hashchange', onChange);
    return () => window.removeEventListener('hashchange', onChange);
  }, []);
  const go = useCallback((page, id) => { window.location.hash = id ? `${page}/${id}` : page; }, []);
  return [route, go];
}

/** The app itself, once there is data to show. */
function Screens({ store, email, signOut, size }) {
  const today = dateString(new Date());
  const data = useSyncExternalStore(store.subscribe, store.get, store.get);
  const names = useMemo(() => {
    const accounts = Object.fromEntries(data.accounts.map((a) => [a.id, a]));
    const categories = Object.fromEntries(data.categories.map((c) => [c.id, c]));
    return {
      account: (id) => accounts[id]?.name || '',
      short: (id) => accounts[id]?.short || '',
      category: (id) => categories[id]?.name || '',
      icon: (id) => categories[id]?.icon || '',
    };
  }, [data.accounts, data.categories]);

  const [route, go] = useRoute();
  const [toast, setToast] = useState(null);
  const toastId = useRef(0);
  const next = useRef(null);
  /** picture: a special moment the theme may have a picture for. wait: let the message on screen finish first. */
  const say = useCallback((title, desc = '', undo, { picture, wait } = {}) => {
    toastId.current += 1;
    const message = { id: toastId.current, title, desc, undo, picture };
    setToast((shown) => {
      next.current = wait && shown ? message : null;
      return wait && shown ? shown : message;
    });
  }, []);
  const closeToast = useCallback((id) => setToast((t) => {
    if (!t || t.id !== id) return t;
    const after = next.current;
    next.current = null;
    return after;
  }), []);

  // an amount just added, for Home to show once
  const [spent, setSpent] = useState(null);
  // leaving Home ends it, so it does not play again on the way back
  useEffect(() => { if (route.page !== 'home') setSpent(null); }, [route.page]);

  const Page = PAGES[route.page];
  const app = { store, data, names, today, go, say, signOut, email, size, spent, setSpent };

  const Nav = size.wide ? SideNav : BottomNav;

  return (
    <>
      <main className="view" style={size.wide ? { left: size.rail, width: size.mainWidth, bottom: 0 } : undefined}>
        <Page key={`${route.page}/${route.id}`} app={app} id={route.id} />
      </main>
      <div className={`toast-spot ${route.page}`}>
        {toast?.picture && <Moment key={toast.id} name={toast.picture} />}
        <Toast toast={toast} onClose={closeToast} />
      </div>
      <Nav page={UNDER_SETTINGS.includes(route.page) ? 'settings' : route.page} go={go} compact={size.rail < 120} />
    </>
  );
}

function Demo({ size }) {
  const store = useMemo(() => {
    const sample = sampleData(dateString(new Date()));
    return createStore(demo === 'empty' ? { ...sample, transactions: [], lending: [] } : sample);
  }, []);
  const [signedIn, setSignedIn] = useState(() => sessionStorage.getItem('river-signed-in') === 'yes');
  const signIn = (yes) => {
    sessionStorage.setItem('river-signed-in', yes ? 'yes' : 'no');
    // leaving the demo goes back to the real sign-in page
    if (!yes && configured) window.location.assign(window.location.pathname);
    else setSignedIn(yes);
  };
  if (!signedIn) return <SignIn demo onSignIn={() => signIn(true)} />;
  return <Screens store={store} email={null} signOut={() => signIn(false)} size={size} />;
}

const REFUSED = 'permission-denied';

function Cloud({ size }) {
  const { words } = useTheme();
  const [user, setUser] = useState(undefined); // undefined while Firebase is still looking
  const [store, setStore] = useState(null);
  const [problem, setProblem] = useState(null);
  const [signInError, setSignInError] = useState('');

  useEffect(() => watchUser(setUser), []);
  useEffect(() => {
    setStore(null);
    setProblem(null);
    if (!user) return undefined;
    return openCloud(user.uid, {
      onReady: setStore,
      onError: (error) => {
        console.error(error);
        setProblem(error.code === REFUSED ? REFUSED : error.code || 'unknown');
      },
    });
  }, [user?.uid]);

  const signIn = () => {
    setSignInError('');
    signInWithGoogle().catch((error) => {
      if (error.code === 'auth/popup-closed-by-user' || error.code === 'auth/cancelled-popup-request') return;
      setSignInError(error.code === 'auth/popup-blocked' ? 'Your browser blocked the Google window. Allow pop-ups and try again.' : `Sign-in failed (${error.code}).`);
    });
  };
  const [stuck, setStuck] = useState('');
  const signOut = async () => {
    setStuck('');
    if (!(await signOutAndClear())) setStuck('Some entries are not uploaded yet. Connect to the internet, then sign out.');
  };

  if (user === undefined) return <Waiting title="Opening…" />;
  if (!user) return <SignIn onSignIn={signIn} onDemo={openDemo} error={signInError} />;
  if (problem === REFUSED) return <Waiting title={words.notInvited} text={`${user.email} can't open this app. Sign in with an invited account.`} onSignOut={signOut} />;
  if (problem) return <Waiting title="Can't reach your data" text={`${problem}. Check the internet and reload.`} onSignOut={signOut} />;
  if (!store) return <Waiting title={words.loading} text={navigator.onLine ? '' : 'The first open needs the internet.'} />;
  return (
    <>
      <Screens store={store} email={user.email} signOut={signOut} size={size} />
      {stuck && <div role="alert" style={{ position: 'absolute', left: 16, right: 16, top: 100, zIndex: 6, background: 'var(--toast)', color: 'var(--on-toast)', borderRadius: 14, padding: 14, fontWeight: 700 }}>{stuck}</div>}
    </>
  );
}

export default function App() {
  const size = useStageSize(useTheme().compactMenu);
  const kind = size.wide ? `stage wide${size.mainWidth >= 700 ? ' roomy' : ''}` : 'stage';
  return (
    <Stage.Provider value={size}>
      <div className={kind} style={{ zoom: size.zoom, width: size.width, height: size.height }}>
        {useCloud ? <Cloud size={size} /> : <Demo size={size} />}
      </div>
    </Stage.Provider>
  );
}
