// The connection to Firebase. The values come from web/.env.local (see .env.example).
import { initializeApp } from 'firebase/app';
import { GoogleAuthProvider, getAuth, onAuthStateChanged, signInWithPopup, signOut } from 'firebase/auth';
import { CACHE_SIZE_UNLIMITED, clearIndexedDbPersistence, initializeFirestore, persistentLocalCache, persistentMultipleTabManager, terminate, waitForPendingWrites } from 'firebase/firestore';

const env = import.meta.env;
export const configured = Boolean(env.VITE_FIREBASE_API_KEY);

let auth, db;
if (configured) {
  const app = initializeApp({
    apiKey: env.VITE_FIREBASE_API_KEY,
    authDomain: env.VITE_FIREBASE_AUTH_DOMAIN,
    projectId: env.VITE_FIREBASE_PROJECT_ID,
    appId: env.VITE_FIREBASE_APP_ID,
  });
  auth = getAuth(app);
  // a copy is kept on the phone, so the app opens at once and works offline
  db = initializeFirestore(app, {
    localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager(), cacheSizeBytes: CACHE_SIZE_UNLIMITED }),
    ignoreUndefinedProperties: true,
  });
}

export { db };
export const watchUser = (fn) => onAuthStateChanged(auth, fn);

export function signInWithGoogle() {
  const provider = new GoogleAuthProvider();
  provider.setCustomParameters({ prompt: 'select_account' });
  return signInWithPopup(auth, provider);
}

/** Signs out and removes the copy on this device. Refuses while entries are still waiting to upload. */
export async function signOutAndClear() {
  const sent = await Promise.race([
    waitForPendingWrites(db).then(() => true),
    new Promise((resolve) => setTimeout(resolve, 4000, false)),
  ]).catch(() => true);
  if (!sent) return false;
  await signOut(auth);
  try {
    await terminate(db);
    await clearIndexedDbPersistence(db);
  } catch {
    // another tab is still open; the copy stays until it closes
  }
  Object.keys(localStorage).filter((k) => k.startsWith('river-synced-')).forEach((k) => localStorage.removeItem(k));
  window.location.reload();
  return true;
}
