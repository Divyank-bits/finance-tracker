import { useState } from 'react';
import { homeSummary, lendingView, rupees } from '../data/calc.js';
import { Boat, Chevron, WaveHeader } from '../ui/parts.jsx';
import { Counter, SloshGauge } from '../ui/river.jsx';

const BADGE = { Pending: '#FFC29E', Partial: '#FFF8E3', Paid: '#B9DDAE' };
const shortDate = (date) => new Date(`${date}T00:00`).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' });

export default function Settings({ app }) {
  const { data, today, go, say, store, signOut, email } = app;
  const budget = data.settings.monthlyBudgetPaise / 100;
  const [draft, setDraft] = useState(String(budget));
  const [name, setName] = useState('');
  const value = Number(draft) || 0;
  const full = Math.max(100000, Math.ceil((budget * 1.25) / 10000) * 10000);

  const monthly = Object.fromEntries(homeSummary(data, today).byAccount);
  const most = Math.max(1, ...Object.values(monthly));
  const loans = lendingView(data.lending, data.transactions).sort((a, b) => b.date.localeCompare(a.date));

  const saveBudget = () => {
    if (value <= 0) return say('Enter a valid budget amount');
    store.setBudget(Math.round(value * 100));
    return say(`Budget updated to ${rupees(value * 100)}`);
  };
  const addAccount = () => {
    if (!name.trim()) return say('Enter an account name');
    const added = store.addAccount(name);
    setName('');
    return say(added ? 'Account added!' : 'That account is already there');
  };
  const markReturned = (loan) => {
    const lentFrom = data.transactions.find((t) => t.id === loan.txId)?.accountId || data.accounts[0].id;
    const undo = store.addTransaction({
      type: 'Recover', categoryId: 'lend-recovery', accountId: lentFrom, amountPaise: loan.outstandingPaise,
      date: today, description: `${loan.person} paid back`, lendingId: loan.id,
    });
    say(`${loan.person} paid back`, rupees(loan.outstandingPaise), undo);
  };

  return (
    <>
      <WaveHeader title="Settings" />
      <div className="scroll stack">
        <div className="columns">
        <div className="col">
        <section className="card" style={{ display: 'flex', gap: 16 }}>
          <div style={{ border: '4px solid #17205C', borderRadius: 20, height: 170, flex: 'none' }}>
            <SloshGauge value={Math.min(100, (value / full) * 100)} onChange={(v) => setDraft(String(Math.max(1, Math.round((v * full) / 100000)) * 1000))} interactive width={112} height={170} radius={15} ticks={5} showValue={false} liquidColor="#1A4FC4" glassColor="#FFF8E3" splash={0.5} aria-label={`Monthly budget. Full is ${rupees(full * 100)}`} />
          </div>
          <div style={{ flex: 1, display: 'flex', flexDirection: 'column', justifyContent: 'space-between', minWidth: 0 }}>
            <h2 className="h2">Monthly budget</h2>
            <Counter value={value} locale="en-IN" prefix="₹" fontSize={40} fontWeight={800} textColor="#17205C" motionBlur={false} intro={false} />
            <input className="field" style={{ marginTop: 0, height: 40 }} inputMode="numeric" aria-label="Budget amount" value={draft} onChange={(e) => setDraft(e.target.value.replace(/[^0-9]/g, '').slice(0, 8))} />
            <button type="button" className="button" onClick={saveBudget}>Save Budget</button>
          </div>
        </section>

        <section className="card">
          <h2 className="h2">Accounts</h2>
          <div className="sub">Water shows this month’s spending</div>
          {data.accounts.map((a) => (
            <div key={a.id} style={{ display: 'flex', alignItems: 'center', gap: 12, height: 36, animation: 'slide .4s ease both' }}>
              <span style={{ flex: 'none', width: 118, fontSize: 17, fontWeight: 700, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{a.name}</span>
              <svg width="194" height="22" viewBox="0 0 194 22" fill="none" strokeLinecap="round" aria-hidden="true">
                <path d="M6 11C40 2 60 20 97 11C134 2 154 20 188 11" stroke="#1A4FC4" strokeWidth={4 + 12 * ((monthly[a.id] || 0) / most)} />
                <path d="M6 11C40 2 60 20 97 11C134 2 154 20 188 11" stroke="#9CC3FF" strokeWidth="2" strokeDasharray="12 22" style={{ animation: 'flow34 1.4s linear infinite' }} />
              </svg>
            </div>
          ))}
          <div style={{ display: 'flex', gap: 8, marginTop: 6 }}>
            <input className="field" style={{ marginTop: 0 }} value={name} onChange={(e) => setName(e.target.value)} placeholder="e.g. Axis Bank" aria-label="New account name" />
            <button type="button" className="button" onClick={addAccount}>Add</button>
          </div>
        </section>

        </div>
        <div className="col">
        <section className="card">
          <h2 className="h2">Lending tracker</h2>
          {!loans.length && <p className="sub">No loans. Use the Lend type to track money you lend.</p>}
          {loans.map((loan) => (
            <div key={loan.id} style={{ display: 'flex', alignItems: 'center', gap: 10, marginTop: 10 }}>
              <div style={{ flex: 'none', position: 'relative', width: 64, height: 42, borderRadius: 12, background: '#1A4FC4', overflow: 'hidden' }}>
                <div style={{ position: 'absolute', left: loan.status === 'Paid' ? 4 : 28, top: 5, animation: loan.status === 'Paid' ? 'none' : 'away 3s ease-in-out infinite alternate' }}><Boat /></div>
              </div>
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 17, fontWeight: 700, lineHeight: 1.2 }}>{loan.person} · {rupees(loan.amountPaise)}</div>
                <div className="sub">
                  Lent {shortDate(loan.date)}{loan.dueDate && loan.status !== 'Paid' ? `, due ${shortDate(loan.dueDate)}` : ''}{loan.status === 'Partial' ? `, ${rupees(loan.returnedPaise)} back` : ''}
                </div>
                {loan.status !== 'Paid' && <button type="button" className="pill" style={{ height: 36, marginTop: 4 }} onClick={() => markReturned(loan)}>Mark returned</button>}
              </div>
              <span style={{ fontSize: 14, fontWeight: 800, borderRadius: 8, padding: '5px 9px', background: BADGE[loan.status] }}>{loan.status}</span>
            </div>
          ))}
        </section>

        <section className="card" style={{ paddingTop: 8, paddingBottom: 8 }}>
          {[['summary', 'Monthly Summary by Account', 'Money in, money out and entry count'], ['import', 'Import Bank Statement', 'PDF, Excel, CSV or BHIM page'], ['cards', 'Credit Cards', 'Limits, due dates and spending'], ['categories', 'Categories and Keywords', 'How imports are sorted'], ['copy', 'Copy from Old Sheet', 'Bring your earlier entries']].map(([page, title, sub]) => (
            <button key={page} type="button" className="link-row" onClick={() => go(page)}>
              <span><span style={{ display: 'block', fontSize: 18, fontWeight: 700, lineHeight: 1.2 }}>{title}</span><span className="sub">{sub}</span></span>
              <Chevron />
            </button>
          ))}
        </section>
        <button type="button" className="button quiet" onClick={signOut}>Sign out</button>
        <p className="sub" style={{ margin: 0, textAlign: 'center' }}>{email ? `Signed in as ${email}` : 'Made-up data. Changes are lost when you reload.'}</p>
        </div>
        </div>
      </div>
    </>
  );
}
