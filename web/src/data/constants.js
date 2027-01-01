export const TYPES = ['Expense', 'Income', 'Transfer', 'Cashback', 'Investment', 'Lend', 'Recover'];

// Money that comes into an account. Everything else leaves it.
export const INWARD = ['Income', 'Cashback', 'Recover'];

const group = (type, list) => list.map(([name, icon, keywords = []]) => ({ id: slug(name), name, type, icon, active: true, keywords }));

export function slug(name) {
  return name.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
}

export const CATEGORIES = [
  ...group('Expense', [
    ['Groceries', '🛒', ['bigbasket', 'blinkit', 'zepto', 'dmart', 'grocery', 'amazon pay in grocery', 'amazon pay grocery']],
    ['Food Orders', '🛵', ['swiggy', 'zomato']],
    ['Eat Out', '🍽️', ['restaurant', 'haldiram', 'dhaba']],
    ['Cafe & Snacks', '☕', ['cafe', 'chai']],
    ['Fuel & Tolls', '⛽', ['petrol', 'fastag', 'indianoil', 'fuel', 'bpcl', 'iocl', 'indian oil', 'hp petrol', 'toll deduction']],
    ['Transport (Uber/Auto)', '🚗', ['uber', 'ola', 'rapido', 'metro']],
    ['Medical & Health', '🏥', ['hospital', 'clinic', 'medical']],
    ['Pharmacy', '💊', ['pharmacy', 'medplus']],
    ['Shopping (Clothing)', '👗', ['myntra', 'amazon pay in e comm']],
    ['Shopping (General)', '🛍️', ['amazon', 'flipkart']],
    ['Electronics & Gadgets', '📱'],
    ['Entertainment', '🎬', ['bookmyshow']],
    ['Gaming', '🎮', ['steam']],
    ['Travel & Holidays', '🧳'],
    ['Flights', '✈️', ['indigo', 'flight', 'airline', 'spicejet', 'air india', 'akasa', 'vistara', 'makemytrip', 'goibibo', 'cleartrip', 'amazon pay in flight']],
    ['Train & Metro', '🚆', ['irctc', 'dmrc', 'nmmc']],
    ['Rent & Maintenance', '🏠', ['rent']],
    ['Bills & Utilities', '💡', ['electricity', 'water bill', 'igst', 'markup fee']],
    ['Internet & Phone', '📶', ['airtel', 'jio', 'vi ']],
    ['Education & Courses', '📚', ['claude', 'chatgpt', 'openai']],
    ['EMI & Loan', '💰', ['emi', 'nach']],
    ['Fitness & Gym', '🏋️', ['gym']],
    ['Gifts & Donations', '🎁'],
    ['Business & Work', '💼'],
    ['Home Repair', '🔧'],
    ['Subscriptions', '📺', ['netflix', 'spotify', 'prime video']],
    ['Vehicle Maintenance & Repairs', '🔧'],
    ['Miscellaneous', '💸'],
    ['Family Transfer', '👨‍👩‍👧'],
  ]),
  ...group('Income', [['Salary', '💰', ['salary']], ['Freelance', '💻'], ['Investment Returns', '💹', ['dividend', 'fnldi', 'dscnb']], ['Rent Income', '🏘️'], ['Family Received', '👨‍👩‍👧'], ['Other Income', '💵']]),
  ...group('Cashback', [['Cashback & Rewards', '🎁', ['cashback']]]),
  ...group('Investment', [['Mutual Fund', '📈', ['mutual fund', 'sip', 'mut/', 'nach/mut']], ['Stocks & Zerodha', '📊', ['zerodha']], ['Fixed Deposit', '🏦', ['fd ']], ['Plot & Property', '🏗️'], ['PPF & NPS', '🛡️', ['ppf', 'nps']], ['Other Investment', '💼']]),
  ...group('Lend', [['Personal Lend', '🤝'], ['Business Lend', '🤝']]),
  ...group('Recover', [['Lend Recovery', '🤝'], ['Refunds', '↩️', ['refund']]]),
];

export const INVESTMENT_CATEGORIES = CATEGORIES.filter((c) => c.type === 'Investment');

const account = (name, kind, short, extra = {}) => ({ id: slug(name), name, short, kind, active: true, openingPaise: 0, ...extra });

export const ACCOUNTS = [
  account('HDFC Bank', 'bank', 'HDFC'),
  account('Union Bank', 'bank', 'Union'),
  account('SBI', 'bank', 'SBI'),
  account('Sapphiro (ICICI)', 'card', 'Sapphiro'),
  account('Millennia (HDFC)', 'card', 'Millennia'),
  account('Amazon (ICICI)', 'card', 'Amazon card'),
  account('Amazon Pay', 'wallet', 'Amazon Pay'),
  account('UPI Lite', 'wallet', 'UPI Lite'),
  account('Cash', 'cash', 'Cash'),
];

// raise this when the built-in keyword lists grow, so existing data gets the new ones
export const KEYWORDS_VERSION = 2;

/** What a new database starts with. */
export function defaultData() {
  return {
    accounts: ACCOUNTS.map((a, order) => ({ ...a, order })),
    categories: CATEGORIES.map((c, order) => ({ ...c, order })),
    settings: { monthlyBudgetPaise: 7000000, alertPercent: 80, keywordsVersion: KEYWORDS_VERSION },
  };
}
