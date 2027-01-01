import { useState } from 'react';
import { cardSummary, rupees } from '../data/calc.js';
import { useTheme } from '../themes/index.js';

const shortDate = (date) => new Date(`${date}T00:00`).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' });
const digits = (text, max) => text.replace(/[^0-9]/g, '').slice(0, max);

function CardForm({ card, onSave, onCancel }) {
  const [form, setForm] = useState({
    name: card?.name || '',
    limit: card?.limitPaise ? String(card.limitPaise / 100) : '',
    statementDay: String(card?.statementDay || ''),
    dueDay: String(card?.dueDay || ''),
    rewardPoints: String(card?.rewardPoints || ''),
    last4: card?.last4 || '',
  });
  const bind = (key, max) => ({
    value: form[key],
    onChange: (e) => setForm({ ...form, [key]: max ? digits(e.target.value, max) : e.target.value }),
  });
  const day = (text) => Math.min(31, Number(text) || 0) || null;
  return (
    <form style={{ display: 'grid', gap: 10, marginTop: 10 }} onSubmit={(e) => {
      e.preventDefault();
      onSave({
        id: card?.id, name: form.name, kind: 'card', limitPaise: (Number(form.limit) || 0) * 100,
        statementDay: day(form.statementDay), dueDay: day(form.dueDay), rewardPoints: Number(form.rewardPoints) || 0,
        last4: form.last4,
      });
    }}>
      <label className="label">Card name<input className="field" {...bind('name')} placeholder="e.g. Axis Ace" /></label>
      <label className="label">Last 4 digits of the card (for bank emails)<input className="field" inputMode="numeric" {...bind('last4', 4)} /></label>
      <label className="label">Credit limit (₹)<input className="field" inputMode="numeric" {...bind('limit', 9)} /></label>
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 10 }}>
        <label className="label">Statement day<input className="field" inputMode="numeric" {...bind('statementDay', 2)} placeholder="1 to 31" /></label>
        <label className="label">Due day<input className="field" inputMode="numeric" {...bind('dueDay', 2)} placeholder="1 to 31" /></label>
      </div>
      <label className="label">Reward points<input className="field" inputMode="numeric" {...bind('rewardPoints', 9)} /></label>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
        <button type="submit" className="button">Save card</button>
        <button type="button" className="button quiet" onClick={onCancel}>Cancel</button>
      </div>
    </form>
  );
}

export default function Cards({ app }) {
  const { data, today, go, say, store } = app;
  const { scenes, words } = useTheme();
  const [editing, setEditing] = useState(null); // a card id, or 'new'
  const cards = data.accounts.filter((a) => a.kind === 'card');
  const [top, setTop] = useState(0); // the card in front of the stack
  const shown = cards[top] || cards[0];
  const save = (input) => {
    if (!store.saveAccount(input)) return say(input.name.trim() ? 'That name is already used' : 'Enter the card name');
    setEditing(null);
    return say('Card saved');
  };

  return (
    <scenes.Screen page="cards" kind="stack narrow" title="Credit cards" onBack={() => go('settings')}>
        {cards.length > 1 && (
          <>
            <scenes.CardRack cards={cards.map((card) => ({ id: card.id, name: card.name, spent: cardSummary(card, data.transactions, today).spent }))} top={top} onPick={(i) => { setTop(i); setEditing(null); }} />
            <p className="sub" style={{ textAlign: 'center', margin: 0 }}>{words.nextCard}</p>
          </>
        )}
        {(shown ? [shown] : []).map((card) => {
          const s = cardSummary(card, data.transactions, today);
          return (
            <section key={card.id} className="card">
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 10 }}>
                <h2 className="h2">{card.name}</h2>
                {editing !== card.id && <button type="button" className="pill" onClick={() => setEditing(card.id)}>Edit</button>}
              </div>
              {editing === card.id ? <CardForm card={card} onSave={save} onCancel={() => setEditing(null)} /> : (
                <>
                  <div style={{ fontSize: 32, fontWeight: 800, marginTop: 4 }}>{rupees(s.spent)}</div>
                  <div className="sub">
                    Spent {s.statement ? `since the ${shortDate(s.statement)} statement` : 'this month'}
                    {card.limitPaise ? `, of ${rupees(card.limitPaise)}` : ''}
                  </div>
                  {card.limitPaise > 0 && (
                    <div style={{ height: 12, borderRadius: 6, background: 'var(--track)', marginTop: 6 }} role="img" aria-label={`${Math.round(s.used * 100)}% of the limit used`}>
                      <div style={{ height: 12, borderRadius: 6, background: s.used > 0.8 ? 'var(--danger)' : 'var(--chart)', width: `${Math.min(100, s.used * 100)}%` }} />
                    </div>
                  )}
                  <div className="sub" style={{ marginTop: 10 }}>{s.due ? `Payment due ${shortDate(s.due)}` : 'Add the due day to see the next due date'}</div>
                  <div className="sub">{s.lastPayment ? `Last payment ${rupees(s.lastPayment.amountPaise)} on ${shortDate(s.lastPayment.date)}` : 'No payment recorded yet'}</div>
                  <div className="sub">Cashback this month {rupees(s.cashback)}{card.rewardPoints ? ` · ${card.rewardPoints.toLocaleString('en-IN')} reward points` : ''}</div>
                </>
              )}
            </section>
          );
        })}
        {editing === 'new'
          ? <section className="card"><h2 className="h2">New card</h2><CardForm onSave={save} onCancel={() => setEditing(null)} /></section>
          : <button type="button" className="button" onClick={() => setEditing('new')}>Add a card</button>}
    </scenes.Screen>
  );
}
