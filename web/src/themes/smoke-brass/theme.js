// Smoke & Brass: a foggy works street in the 1920s and its betting shop. Ten gas lamps are the month's money.
// The street, the shop and every picture are our own, drawn by our own code.
const LAMPS = Array.from({ length: 11 }, (_, n) => n);

export default {
  id: 'smoke-brass',
  name: 'Smoke & Brass',
  preview: 'preview.webp',
  fonts: {
    link: 'https://fonts.googleapis.com/css2?family=Bitter:wght@500;600;700;800&family=Fredericka+the+Great&family=Hepta+Slab:wght@700;800;900&display=swap',
    text: "'Bitter', serif",
    heading: "'Hepta Slab', 'Bitter', serif",
    headingWeight: 800,
  },
  words: {
    signIn: ['Your money,', 'in good hands.'],
    notInvited: 'Not in the book',
    loading: 'Lighting the lamps…',
    chartsNote: '',
    spending: ['Where', 'it went'],
    trend: 'Month by month',
    nothingSpent: 'Nothing on the board. No money went out in this time.',
    invested: 'Coins put away',
    accountsNote: 'Spent this month',
    nextCard: 'Tap a safe to open it',
  },
  pictures: {
    // the street with 0 to 10 lit lamps; only the one that is needed is loaded
    ...Object.fromEntries(['phone', 'wide'].flatMap((size) => [...LAMPS, 'over'].map((n) => [`${size}-${n}`, `${size}-${n}.webp`]))),
    'gate-phone': 'gate-phone.webp',
    'gate-wide': 'gate-wide.webp',
    strip: 'strip.webp',
    gauge: 'gauge.webp',
    desk: 'desk.webp',
    stamp: 'stamp.webp',
    'safe-open': 'safe-open.webp',
    'safe-shut': 'safe-shut.webp',
    letter: 'letter.webp',
    'letter-box': 'letter-box.webp',
    'entry-saved': 'entry-saved.webp',
    'nothing-found': 'nothing-found.webp',
    'statement-read': 'statement-read.webp',
    'loan-returned': 'loan-returned.webp',
    'over-budget': 'over-budget.webp',
  },
  scenes: () => import('./scenes/index.jsx'),
};
