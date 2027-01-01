import { Suspense, lazy, useRef, useState } from 'react';
import Stepper, { Step } from '../reactbits/Stepper.jsx';
import { live, rupees } from '../data/calc.js';
import { CHOICES, categoryFor, otherAccount, reviewRows, toEntries } from '../data/review.js';
import { readStatement } from '../data/readFile.js';
import { FILE_NAMES, SOURCES } from '../data/statements.js';
import { WaveHeader } from '../ui/parts.jsx';

// only fetched when Import is opened
const Folder = lazy(() => import('../reactbits/Folder.jsx'));

const ACCEPT = { pdf: '.pdf', sheet: '.xls,.xlsx,.csv,.tsv', bhim: '.html,.htm' };
const shortDate = (date) => new Date(`${date}T00:00`).toLocaleDateString('en-IN', { day: 'numeric', month: 'short', year: 'numeric' });
const count = (n) => `${n} ${n === 1 ? 'entry' : 'entries'}`;

/** Made-up rows, so the check screen can be tried in the demo. */
function sampleStatement(accountId, data, today) {
  const rows = [];
  const known = live(data.transactions).filter((t) => t.accountId === accountId && t.type === 'Expense').sort((a, b) => b.date.localeCompare(a.date))[0];
  if (known) rows.push({ date: known.date, direction: 'out', amountPaise: known.amountPaise, description: known.description });
  const moved = live(data.transactions).find((t) => t.type === 'Expense' && t.accountId !== accountId && t.description === 'UPI to own account');
  if (moved) rows.push({ date: moved.date, direction: 'in', amountPaise: moved.amountPaise, description: 'UPI received from own account' });
  rows.push({ date: today, direction: 'out', amountPaise: 43800, description: 'SWIGGY order 8812', bankRef: 'S8812' });
  rows.push({ date: today, direction: 'out', amountPaise: 129900, description: 'UPI/RK TRADERS/771203', bankRef: 'S7712' });
  return rows;
}

function Row({ r, data, names, change }) {
  const moves = r.type === 'Transfer';
  const setType = (type) => {
    const text = `${r.description} ${r.fullText || ''}`;
    const moving = type === 'Transfer';
    const { categoryId } = categoryFor(type, text, data.categories);
    change(r.key, {
      type, categoryId, toCheck: false, join: moving && Boolean(r.pair),
      otherAccountId: moving ? r.otherAccountId || otherAccount(text, r.accountId, r.direction, data.accounts) : null,
    });
  };
  const joined = r.pair && r.join;
  return (
    <section className="card" style={{ opacity: r.include ? 1 : 0.6 }}>
      <label style={{ display: 'flex', gap: 10, alignItems: 'center' }}>
        <input type="checkbox" checked={r.include} onChange={(e) => change(r.key, { include: e.target.checked })} style={{ width: 22, height: 22, flex: 'none' }} />
        <span style={{ flex: 1, minWidth: 0 }}>
          <span style={{ display: 'block', fontSize: 17, fontWeight: 700, overflowWrap: 'anywhere' }}>{r.description}</span>
          <span className="sub">{shortDate(r.date)}</span>
        </span>
        <span className={r.direction === 'in' ? 'money-in' : ''} style={{ fontSize: 20, fontWeight: 800 }}>{r.direction === 'in' ? '+' : '−'}{rupees(r.amountPaise)}</span>
      </label>
      {r.duplicate && <p className="sub" style={{ margin: '8px 0 0' }}><strong>Already added.</strong> Tick it only if this is a second payment.</p>}
      {r.pair && (
        <label className="sub" style={{ display: 'flex', gap: 8, marginTop: 8 }}>
          <input type="checkbox" checked={Boolean(r.join)} onChange={(e) => change(r.key, { join: e.target.checked, include: true })} />
          The same amount is already on {names.short(r.pair.accountId)}. Join them into one Transfer.
        </label>
      )}
      {r.include && !joined && (
        <div style={{ display: 'grid', gridTemplateColumns: 'minmax(0, 2fr) minmax(0, 3fr)', gap: 8, marginTop: 8 }}>
          <label className="label">Type
            <select className="field" style={{ padding: '0 4px' }} value={r.type} onChange={(e) => setType(e.target.value)}>
              {CHOICES[r.direction].map((type) => <option key={type}>{type}</option>)}
            </select>
          </label>
          {moves ? (
            <label className="label">{r.direction === 'in' ? 'Came from' : 'Went to'}
              <select className="field" style={{ padding: '0 4px' }} value={r.otherAccountId || ''} onChange={(e) => change(r.key, { otherAccountId: e.target.value, toCheck: false })}>
                {data.accounts.filter((a) => a.id !== r.accountId).map((a) => <option key={a.id} value={a.id}>{a.short}</option>)}
              </select>
            </label>
          ) : (
            <label className="label">{r.toCheck ? 'Category (check)' : 'Category'}
              <select className="field" style={{ padding: '0 4px' }} value={r.categoryId || ''} onChange={(e) => change(r.key, { categoryId: e.target.value, toCheck: false })}>
                {data.categories.filter((c) => c.active && c.type === r.type).map((c) => <option key={c.id} value={c.id}>{c.icon} {c.name}</option>)}
              </select>
            </label>
          )}
        </div>
      )}
    </section>
  );
}

export default function Import({ app }) {
  const { data, names, today, go, say, store, email } = app;
  const [accountId, setAccountId] = useState(SOURCES[0].accountId);
  const [rows, setRows] = useState(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const [locked, setLocked] = useState(null); // a chosen file that needs its password
  const [password, setPassword] = useState('');
  const [over, setOver] = useState(false);
  const picker = useRef(null);
  const source = SOURCES.find((s) => s.accountId === accountId);
  const change = (key, patch) => setRows((list) => list.map((r) => (r.key === key ? { ...r, ...patch } : r)));
  const chosen = rows?.filter((r) => r.include) || [];
  const sum = (direction) => rows.filter((r) => r.direction === direction).reduce((n, r) => n + r.amountPaise, 0);

  const check = (found) => setRows(reviewRows([...found].sort((a, b) => a.date.localeCompare(b.date)), accountId, data));
  const read = async (file, secret) => {
    if (!file || busy) return;
    setBusy(true);
    setError('');
    try {
      check(await readStatement(file, accountId, secret));
      setLocked(null);
      setPassword('');
    } catch (problem) {
      if (problem.needsPassword) {
        setLocked(file);
        setError(secret ? problem.message : '');
      } else {
        setLocked(null);
        setError(problem.message);
      }
    } finally {
      setBusy(false);
    }
  };
  const pick = (id) => { setAccountId(id); setError(''); setLocked(null); setPassword(''); };

  const save = () => {
    const { add, change: joins } = toEntries(rows);
    const undos = [store.importTransactions(add)];
    joins.forEach((j) => undos.push(store.updateTransaction(j.id, j.patch)));
    go('history');
    say(`${count(add.length + joins.length)} saved`, joins.length ? `${joins.length} joined into a Transfer` : '', () => undos.reverse().forEach((u) => u()));
  };

  return (
    <>
      <WaveHeader title={rows ? 'Check entries' : 'Import'} onBack={() => (rows ? setRows(null) : go('settings'))} />
      <div className="scroll stack narrow">
        <Stepper step={rows ? 2 : 1} theme="light" accentColor="#1A4FC4" frame={false} showFooter={false} disableStepIndicators width="100%">
          <Step title="Choose" />
          <Step title="Check" />
          <Step title="Save" />
        </Stepper>
        {!rows && (
          <section className="card" style={{ outline: over ? '3px dashed #1A4FC4' : 'none' }}
            onDragOver={(e) => { e.preventDefault(); setOver(true); }} onDragLeave={() => setOver(false)}
            onDrop={(e) => { e.preventDefault(); setOver(false); read(e.dataTransfer.files[0]); }}>
            <h2 className="h2">Which statement?</h2>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, marginTop: 10 }}>
              {SOURCES.filter((s) => data.accounts.some((a) => a.id === s.accountId)).map((s) => (
                <button key={s.accountId} type="button" className="pill" aria-pressed={accountId === s.accountId} onClick={() => pick(s.accountId)}>{names.short(s.accountId)}</button>
              ))}
            </div>
            <p className="sub">Entries go to {names.account(accountId)}. Takes {source.files.map((f) => FILE_NAMES[f]).join(' or ')}.</p>
            <input ref={picker} type="file" hidden accept={source.files.map((f) => ACCEPT[f]).join(',')}
              onChange={(e) => { read(e.target.files[0]); e.target.value = ''; }} />
            {/* the folder is a second way in; the button below does the same for keyboards */}
            <div aria-hidden="true" onClick={() => !busy && picker.current.click()} style={{ display: 'flex', justifyContent: 'center', padding: '18px 0 12px', minHeight: 150, cursor: 'pointer' }}>
              <Suspense fallback={null}>
                <Folder decorative size={0.75} open={busy || over} onOpenChange={() => {}} items={source.files.map((f) => FILE_NAMES[f])} color="#1A4FC4" theme="light" draggable={false} zoomOnClick={false} closeOnOutsideClick={false} />
              </Suspense>
            </div>
            <button type="button" className="button" style={{ width: '100%' }} disabled={busy} onClick={() => picker.current.click()}>{busy ? 'Reading…' : 'Choose file'}</button>
            {locked && (
              <form style={{ marginTop: 10 }} onSubmit={(e) => { e.preventDefault(); read(locked, password); }}>
                <label className="label">Password for {locked.name}
                  <input className="field" type="password" autoComplete="off" value={password} onChange={(e) => setPassword(e.target.value)} />
                </label>
                <button type="submit" className="button" style={{ width: '100%', marginTop: 8 }} disabled={busy || !password}>Open file</button>
              </form>
            )}
            {error && <p role="alert" style={{ color: '#8E1B14', fontWeight: 800, marginBottom: 0 }}>{error}</p>}
            <p className="sub" style={{ marginBottom: 0 }}>The file is read on this device. It is not uploaded, and the password is not kept.</p>
            {!email && (
              <button type="button" className="button quiet" style={{ width: '100%', marginTop: 10 }} onClick={() => check(sampleStatement(accountId, data, today))}>Try with a sample</button>
            )}
          </section>
        )}
        {rows && (
          <section className="card">
            <h2 className="h2">{count(rows.length)} found</h2>
            <div className="sub">{names.account(accountId)} · {shortDate(rows[0].date)} to {shortDate(rows.at(-1).date)}</div>
            <div className="sub">Money out {rupees(sum('out'))} · money in <span className="money-in">{rupees(sum('in'))}</span></div>
            {rows.some((r) => r.duplicate) && <div className="sub">{rows.filter((r) => r.duplicate).length} already added, left unticked</div>}
            <button type="button" className="pill" style={{ marginTop: 8 }}
              onClick={() => setRows((list) => list.map((r) => ({ ...r, include: !chosen.length && !r.duplicate })))}>{chosen.length ? 'Untick all' : 'Tick all new'}</button>
          </section>
        )}
        {rows?.map((r) => <Row key={r.key} r={r} data={data} names={names} change={change} />)}
        {rows && <button type="button" className="button" style={{ height: 56, fontSize: 20 }} disabled={!chosen.length} onClick={save}>Save {count(chosen.length)}</button>}
      </div>
    </>
  );
}
