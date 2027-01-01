// Keeps the store and Firestore in step. Everything is under users/{your id}/.
import { Timestamp, collection, doc, getDocsFromCache, onSnapshot, query, serverTimestamp, where, writeBatch } from 'firebase/firestore';
import { db } from './firebase.js';
import { defaultData } from './constants.js';
import { createStore } from './store.js';

const SMALL = ['lending', 'accounts', 'categories', 'settings'];
const BATCH = 450; // Firestore takes at most 500 writes at once

const record = (snap) => {
  const data = snap.data({ serverTimestamps: 'estimate' });
  return { ...data, id: snap.id, updatedAt: data.updatedAt?.toMillis?.() ?? Date.now() };
};

/**
 * Opens one person's data. onReady is called once there is something true to show;
 * onError when the database refuses or cannot be reached.
 */
export function openCloud(uid, { onReady, onError }) {
  const folder = (name) => collection(db, 'users', uid, name);
  const stops = [];
  let stopped = false;

  function persist(writes) {
    for (let i = 0; i < writes.length; i += BATCH) {
      const batch = writeBatch(db);
      writes.slice(i, i + BATCH).forEach((w) => {
        batch.set(doc(folder(w.collection), w.id), { ...w.doc, updatedAt: serverTimestamp() });
      });
      // not awaited: offline, it is sent later
      batch.commit().catch(onError);
    }
  }
  const store = createStore({}, persist);

  // Ready once the accounts, categories, budget and every entry are here.
  let entries = false;
  let ready = false;
  const fresh = new Set(); // what the server has confirmed
  let upgraded = false;
  const check = () => {
    const { settings, accounts, categories } = store.get();
    if (stopped || !entries || !settings || !accounts.length || !categories.length) return;
    // never from this device's old copy, or newer edits could be written over
    if (!upgraded && fresh.has('settings') && fresh.has('categories')) {
      upgraded = true;
      store.upgrade();
    }
    if (ready) return;
    ready = true;
    onReady(store);
  };

  // A new database gets the accounts, categories and budget, once.
  let seeded = false;
  function seed() {
    if (seeded) return;
    seeded = true;
    const start = defaultData();
    persist([
      ...start.accounts.map((a) => ({ collection: 'accounts', id: a.id, doc: a })),
      ...start.categories.map((c) => ({ collection: 'categories', id: c.id, doc: c })),
      { collection: 'settings', id: 'app', doc: start.settings },
    ]);
  }

  function listen(name, source, onServer) {
    stops.push(onSnapshot(source, { includeMetadataChanges: true }, (snap) => {
      const changed = snap.docChanges().filter((c) => c.type !== 'removed').map((c) => record(c.doc));
      if (changed.length) store.receive(name, changed);
      if (!snap.metadata.fromCache) {
        fresh.add(name);
        onServer?.(snap);
      }
      check();
    }, onError));
  }

  async function start() {
    SMALL.forEach((name) => listen(name, folder(name), name === 'settings' ? (snap) => { if (snap.empty) seed(); } : undefined));

    // Entries: take the copy on this device, then ask only for what changed since.
    const flag = `river-synced-${uid}`;
    const complete = localStorage.getItem(flag) === 'yes';
    const cached = complete ? await getDocsFromCache(folder('transactions')).catch(() => null) : null;
    if (stopped) return;
    let newest = 0;
    if (cached && !cached.empty) {
      store.receive('transactions', cached.docs.map(record));
      cached.docs.filter((d) => !d.metadata.hasPendingWrites).forEach((d) => { newest = Math.max(newest, d.data().updatedAt?.toMillis?.() || 0); });
    }
    // five minutes of overlap, to be safe
    const source = newest
      ? query(folder('transactions'), where('updatedAt', '>', Timestamp.fromMillis(newest - 300000)))
      : folder('transactions');
    // a device that has synced once can show its own copy straight away, even offline
    if (complete) entries = true;
    listen('transactions', source, () => {
      entries = true;
      localStorage.setItem(flag, 'yes');
    });
    check();
  }
  start().catch(onError);

  return () => {
    stopped = true;
    stops.forEach((stop) => stop());
  };
}
