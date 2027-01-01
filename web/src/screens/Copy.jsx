import { useRef, useState } from 'react';
import { waitForPendingWrites } from 'firebase/firestore';
import { db } from '../data/firebase.js';
import { rupees } from '../data/calc.js';
import { compareCopy, planCopy, readBook } from '../data/sheetCopy.js';
import { useTheme } from '../themes/index.js';

const shortDate = (date) => new Date(`${date}T00:00`).toLocaleDateString('en-IN', { day: 'numeric', month: 'short', year: 'numeric' });

export default function Copy({ app }) {
  const { names, go, store, email } = app;
  const { scenes } = useTheme();
  const [plan, setPlan] = useState(null);
  const [done, setDone] = useState(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const picker = useRef(null);
  const report = plan?.report;

  const read = async (file) => {
    if (!file) return;
    setBusy(true);
    setError('');
    setDone(null);
    try {
      setPlan(planCopy(await readBook(await file.arrayBuffer()), store.get(), store.has));
    } catch (problem) {
      setPlan(null);
      setError(problem.message);
    } finally {
      setBusy(false);
    }
  };

  const copy = async () => {
    setBusy(true);
    store.copyIn(plan.writes);
    const check = compareCopy(plan.entries, store.get().transactions);
    setDone({ ...check, sent: !email });
    if (email) {
      // resolves once the database has everything
      await waitForPendingWrites(db);
      setDone({ ...check, sent: true });
    }
    setBusy(false);
  };

  return (
    <scenes.Screen page="copy" kind="stack narrow" title="Copy from the Sheet" onBack={() => go('settings')}>
        <section className="card">
          <p className="sub" style={{ marginTop: 0 }}>In the old Google Sheet choose File, Download, Microsoft Excel. Then choose that file here. The Sheet is not changed, and nothing is deleted.</p>
          <input ref={picker} type="file" hidden accept=".xlsx" onChange={(e) => { read(e.target.files[0]); e.target.value = ''; }} />
          <button type="button" className="button" style={{ width: '100%' }} disabled={busy} onClick={() => picker.current.click()}>{busy ? 'Working…' : 'Choose file'}</button>
          {error && <p role="alert" style={{ color: 'var(--danger-text)', fontWeight: 800, marginBottom: 0 }}>{error}</p>}
        </section>
        {report && (
          <section className="card">
            <h2 className="h2">{report.found} entries in the Sheet</h2>
            <div className="sub">{report.adding} to add{report.found > report.adding ? `, ${report.found - report.adding} already copied` : ''}</div>
            <div className="sub">{report.loans} lending rows · {report.doubles.length} possible doubles, to be marked “To check”</div>
            {report.repeatedIds > 0 && <div className="sub">{report.repeatedIds} IDs are used twice in the Sheet; each entry is kept separately</div>}
            {report.monthDiffers > 0 && <div className="sub" style={{ color: 'var(--danger-text)' }}>{report.monthDiffers} entries have a Month in the Sheet that differs from their date. The date is used.</div>}
            {report.newAccounts.length > 0 && <div className="sub">New accounts: {report.newAccounts.join(', ')}</div>}
            {report.newCategories.length > 0 && <div className="sub">New categories: {report.newCategories.join(', ')}</div>}
            {report.skipped.length > 0 && <div className="sub" style={{ color: 'var(--danger-text)' }}>Not copied: {report.skipped.map((s) => `row ${s.row} (${s.why})`).join(', ')}</div>}
            {!done && <button type="button" className="button" style={{ width: '100%', marginTop: 10 }} disabled={busy || !plan.writes.length} onClick={copy}>{plan.writes.length ? `Copy ${report.adding} entries` : 'Nothing new to copy'}</button>}
          </section>
        )}
        {done && (
          <section className="card" role="status">
            <h2 className="h2">{done.wrong.length ? 'Totals differ' : 'Totals match'}</h2>
            <div className="sub">{done.checked} account months checked{done.wrong.length ? `. Different: ${done.wrong.map((k) => k.replaceAll('|', ' ')).join(', ')}` : ', count and amount the same as the Sheet'}</div>
            <div className="sub">{done.sent ? 'Saved.' : 'Sending to the database…'}</div>
          </section>
        )}
        {report?.doubles.length > 0 && (
          <section className="card">
            <h2 className="h2">Possible doubles</h2>
            <p className="sub" style={{ marginTop: 4 }}>Same day, amount, account and type. All are kept.</p>
            {report.doubles.map((g) => (
              <div key={g.items[0].id} style={{ borderTop: '2px solid color-mix(in srgb, var(--line) 13%, transparent)', padding: '6px 0' }}>
                <div style={{ fontWeight: 800 }}>{shortDate(g.items[0].date)} · {rupees(g.items[0].amountPaise)} · {names.short(g.items[0].accountId)}{g.exact ? ' · same words' : ''}</div>
                {g.items.map((t) => <div key={t.id} className="sub" style={{ overflowWrap: 'anywhere' }}>{t.description || '(no description)'}{t.row ? ` (row ${t.row})` : ' (added here)'}</div>)}
              </div>
            ))}
          </section>
        )}
    </scenes.Screen>
  );
}
