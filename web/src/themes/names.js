// Every name a theme may use. The theme test fails on any other name, so typing mistakes are found early.

/** Parts of the screen a theme may draw itself (its scenes/index.jsx). Anything left out is drawn by River. */
export const SCENES = [
  'Screen', // the title and the scrolling page around every screen but Home and Add
  'Brand', // the small mark at the top of the computer menu
  'Home', // the whole Home screen, from ready-made parts
  'Add', // the whole Add screen, from ready-made parts
  'DaySign', // History: the name of a day
  'Entry', // History: what stands around one entry
  'HistoryEnd', // History: after the last entry
  'SpendingChart', // Charts: spending by category
  'AccountBar', // Charts: one account's share
  'Plant', // Charts: one month of investments
  'CardRack', // Credit cards: choosing a card
  'ImportPicture', // Import: where the file goes in
  'BudgetGauge', // Settings: the monthly budget
  'AccountLevel', // Settings: what one account spent this month
  'LoanMark', // Settings: beside one loan
  'SignIn', // around the sign-in words and button
  'Waiting', // around a short message while nothing else can be shown
];

/** Small pictures for special moments. A theme that names none shows none. */
export const MOMENTS = ['entry-saved', 'nothing-found', 'statement-read', 'loan-returned', 'over-budget'];

/** What theme.js may hold. */
export const KEYS = ['id', 'name', 'preview', 'fonts', 'words', 'pictures', 'compactMenu', 'scenes'];

/** '--money-in: #0A5231;' → { moneyIn: '#0A5231' } */
export function readColours(css) {
  const found = {};
  for (const [, name, value] of css.matchAll(/--([a-z0-9-]+):\s*([^;]+);/g)) {
    found[name.replace(/-([a-z0-9])/g, (_, letter) => letter.toUpperCase())] = value.trim();
  }
  return found;
}

/** moneyIn → '--money-in', invest1 → '--invest-1' */
export const cssName = (name) => `--${name.replace(/([A-Z]|\d+)/g, (part) => `-${part.toLowerCase()}`)}`;
