// The Vault Job: your money is gold in a vault, and you planned its locks. The story, the places and the pictures are all our own.
// Every picture was drawn by our own code.
const PAGES = ['cards', 'import', 'categories', 'summary', 'settings', 'copy'];

export default {
  id: 'vault-job',
  name: 'The Vault Job',
  preview: 'preview.webp',
  fonts: {
    link: 'https://fonts.googleapis.com/css2?family=Archivo:wght@500;600;700;800&family=Big+Shoulders+Stencil:wght@800;900&family=League+Gothic&family=Londrina+Solid:wght@900&display=swap',
    text: "'Archivo', sans-serif",
    heading: "'League Gothic', 'Archivo', sans-serif",
    headingWeight: 400,
  },
  words: {
    signIn: ['Your money,', 'locked safe.'],
    notInvited: 'Not on the list',
    loading: 'Opening the vault…',
    chartsNote: '',
    spending: ['Where the', 'gold went'],
    trend: 'Month by month',
    nothingSpent: 'No gold left the vault in this time.',
    invested: 'Gold you put away',
    accountsNote: 'Spent this month',
    nextCard: 'Tap a box to pull it out',
  },
  pictures: {
    ...Object.fromEntries(['phone', 'wide'].flatMap((size) => ['empty', 'full', 'alarm', 'door'].map((what) => [`${size}-${what}`, `${size}-${what}.webp`]))),
    ...Object.fromEntries(PAGES.map((page) => [`strip-${page}`, `strip-${page}.webp`])),
    'wide-shut': 'wide-shut.webp',
    'gate-phone': 'gate-phone.webp',
    'gate-wide': 'gate-wide.webp',
    bag: 'bag.webp',
    dial: 'dial.webp',
    'box-open': 'box-open.webp',
    'box-shut': 'box-shut.webp',
    press: 'press.webp',
    'press-empty': 'press-empty.webp',
    'entry-saved': 'entry-saved.webp',
    'nothing-found': 'nothing-found.webp',
    'statement-read': 'statement-read.webp',
    'loan-returned': 'loan-returned.webp',
    'over-budget': 'over-budget.webp',
  },
  scenes: () => import('./scenes/index.jsx'),
};
