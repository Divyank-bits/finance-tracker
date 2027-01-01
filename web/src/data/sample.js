// Made-up data only. It is rebuilt around today's date so this month is never empty.
import { defaultData, slug } from './constants.js';
import { addMonths, monthOf } from './calc.js';

export function sampleData(today) {
  let seed = 7;
  const random = () => { seed = (seed * 48271) % 2147483647; return seed / 2147483647; };
  const between = (a, b) => Math.round((a + random() * (b - a)) / 10) * 10;

  const transactions = [];
  const lending = [];
  let n = 0;
  const add = (month, day, type, account, category, description, amount, extra = {}) => {
    const date = `${month}-${String(day).padStart(2, '0')}`;
    if (date > today) return null;
    n += 1;
    const tx = {
      id: `sample-${n}`, date, month, type, amountPaise: amount * 100,
      accountId: slug(account), toAccountId: null, categoryId: category ? slug(category) : null,
      description, note: '', cashbackPaise: 0, lendingId: null, source: 'manual',
      bankRef: null, toCheck: false, createdAt: n, updatedAt: n, deleted: false, ...extra,
    };
    transactions.push(tx);
    return tx;
  };
  const lend = (month, day, person, amount, due) => {
    const id = `loan-${slug(person)}`;
    const tx = add(month, day, 'Lend', 'SBI', 'Personal Lend', `Lent to ${person}`, amount, { lendingId: id });
    if (tx) lending.push({ id, person, amountPaise: tx.amountPaise, date: tx.date, dueDate: due, note: '', closed: false });
    return id;
  };

  const now = monthOf(today);
  for (let back = 7; back >= 0; back -= 1) {
    const month = addMonths(now, -back);
    add(month, 1, 'Income', 'HDFC Bank', 'Salary', 'Salary', 85000);
    add(month, 1, 'Expense', 'HDFC Bank', 'Rent & Maintenance', 'House rent', 18000);
    add(month, 3, 'Expense', 'Millennia (HDFC)', 'Internet & Phone', 'Airtel broadband', 999);
    add(month, 5, 'Investment', 'HDFC Bank', 'Mutual Fund', 'Monthly SIP', 10000);
    add(month, 6, 'Expense', 'HDFC Bank', 'Groceries', 'BigBasket order', between(1400, 2400));
    add(month, 8, 'Expense', 'Amazon (ICICI)', 'Shopping (General)', 'Amazon order', between(700, 3200));
    add(month, 9, 'Expense', 'UPI Lite', 'Transport (Uber/Auto)', 'Metro card top-up', 300);
    add(month, 10, 'Transfer', 'HDFC Bank', null, 'Moved to SBI', 5000, { toAccountId: slug('SBI') });
    add(month, 11, 'Expense', 'Sapphiro (ICICI)', 'Fuel & Tolls', 'IndianOil petrol', between(1800, 3000));
    add(month, 12, 'Investment', 'HDFC Bank', 'Stocks & Zerodha', 'Zerodha', between(3000, 7000));
    add(month, 13, 'Expense', 'Amazon Pay', 'Food Orders', 'Swiggy dinner', between(300, 700));
    add(month, 15, 'Expense', 'HDFC Bank', 'Bills & Utilities', 'Electricity bill', between(1000, 1700));
    add(month, 16, 'Cashback', 'Amazon Pay', 'Cashback & Rewards', 'Amazon cashback', between(60, 220));
    add(month, 18, 'Expense', 'Millennia (HDFC)', 'Eat Out', 'Restaurant', between(900, 2200));
    add(month, 20, 'Expense', 'Union Bank', 'Groceries', 'DMart', between(900, 2600));
    add(month, 21, 'Expense', 'Cash', 'Cafe & Snacks', 'Chai and snacks', between(80, 260));
    add(month, 23, 'Expense', 'Sapphiro (ICICI)', 'Subscriptions', 'Netflix', 649);
    add(month, 26, 'Expense', 'SBI', 'Pharmacy', 'MedPlus pharmacy', between(250, 900));
    add(month, 28, 'Expense', 'Amazon Pay', 'Food Orders', 'Zomato lunch', between(250, 600));
    if (back % 3 === 0) add(month, 24, 'Investment', 'SBI', 'PPF & NPS', 'PPF deposit', 5000);
  }
  // an earlier SBI import that was really money moved to HDFC, for the import check screen
  add(now, Math.min(2, Number(today.slice(8))), 'Expense', 'SBI', 'Miscellaneous', 'UPI to own account', 3000, { id: 'sample-check', source: 'import', toCheck: true });
  lend(addMonths(now, -2), 2, 'Priya', 2000, '');
  add(addMonths(now, -1), 14, 'Recover', 'SBI', 'Lend Recovery', 'Priya paid back', 2000, { lendingId: 'loan-priya' });
  lend(addMonths(now, -1), 15, 'Rahul', 5000, `${addMonths(now, 1)}-15`);

  return {
    transactions,
    lending,
    ...defaultData(),
  };
}
