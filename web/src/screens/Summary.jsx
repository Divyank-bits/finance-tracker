import { useState } from 'react';
import { MONTH_NAMES, monthlyMatrix, rupees } from '../data/calc.js';
import { useTheme } from '../themes/index.js';

const Cell = ({ cell }) => (
  <td>
    {cell?.count ? (
      <>
        {cell.out > 0 && <div>−{rupees(cell.out)}</div>}
        {cell.in > 0 && <div className="money-in">+{rupees(cell.in)}</div>}
        <small>{cell.count} {cell.count === 1 ? 'entry' : 'entries'}</small>
      </>
    ) : '—'}
  </td>
);

const shortDate = (d) => (d ? `${Number(d.slice(8))} ${MONTH_NAMES[Number(d.slice(5, 7)) - 1]}` : '—');

export default function Summary({ app }) {
  const { data, today, go } = app;
  const { scenes } = useTheme();
  const thisYear = Number(today.slice(0, 4));
  const firstYear = Math.min(thisYear, ...data.transactions.map((t) => Number(t.date.slice(0, 4))));
  const [year, setYear] = useState(String(thisYear));
  const m = monthlyMatrix(data.transactions, year, today);
  const accounts = data.accounts;

  return (
    <scenes.Screen page="summary" kind="stack full" title="Monthly summary" onBack={() => go('settings')}>
        <select className="field" aria-label="Year" value={year} onChange={(e) => setYear(e.target.value)}>
          {Array.from({ length: thisYear - firstYear + 1 }, (_, i) => String(thisYear - i)).map((y) => <option key={y}>{y}</option>)}
        </select>
        {!m.all.count && <p style={{ fontWeight: 700 }}>No entries in {year}.</p>}
        <div className="card" style={{ padding: 0, overflow: 'auto' }}>
          <table className="matrix">
            <thead>
              <tr><th scope="col">Month</th>{accounts.map((a) => <th key={a.id} scope="col">{a.short}</th>)}<th scope="col">All accounts</th></tr>
            </thead>
            <tbody>
              {m.monthKeys.map((key) => (
                <tr key={key}>
                  <th scope="row">{MONTH_NAMES[Number(key.slice(5)) - 1]}</th>
                  {accounts.map((a) => <Cell key={a.id} cell={m.cells[`${key}|${a.id}`]} />)}
                  <Cell cell={m.months[key]} />
                </tr>
              ))}
              <tr>
                <th scope="row">Year</th>
                {accounts.map((a) => <Cell key={a.id} cell={m.accounts[a.id]} />)}
                <Cell cell={m.all} />
              </tr>
              <tr>
                <th scope="row">Last entry</th>
                {accounts.map((a) => <td key={a.id}>{shortDate(m.lastEntry[a.id])}</td>)}
                <td>{shortDate(Object.values(m.lastEntry).sort().pop())}</td>
              </tr>
            </tbody>
          </table>
        </div>
        <p className="sub" style={{ margin: 0 }}>Money in is Income, Cashback and Recover. Money out is Expense, Investment and Lend. Transfers are only counted as entries. Swipe the table sideways for more accounts.</p>
    </scenes.Screen>
  );
}
