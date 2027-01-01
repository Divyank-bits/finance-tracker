// Ninja Village: every screen is a place in the village.
// Its pictures are in web/public/themes/ninja-village/ and are not in git: put your own there, with these names.
export default {
  id: 'ninja-village',
  name: 'Ninja Village',
  preview: 'preview.webp',
  compactMenu: true,
  fonts: {
    link: 'https://fonts.googleapis.com/css2?family=Anek+Latin:wght@500..800&family=Knewave&display=swap',
    text: "'Anek Latin', sans-serif",
    heading: "'Knewave', 'Anek Latin', sans-serif",
    headingWeight: 400,
  },
  words: {
    signIn: ['Your money,', 'your village.'],
    notInvited: 'Not your village',
    loading: 'Opening the gate…',
    chartsNote: '',
    spending: ['Where', 'it went'],
    trend: 'Month by month',
    nothingSpent: 'Nothing spent in this time.',
    invested: 'Trees you planted',
    accountsNote: 'Spent this month',
    nextCard: 'Choose a tag to see that card',
  },
  pictures: {
    village: 'village.webp',
    'village-large': 'village-large.webp',
    'stone-faces': 'stone-faces.webp',
    'entry-saved': 'entry-saved.webp',
    'nothing-found': 'nothing-found.webp',
    'statement-read': 'statement-read.webp',
    'loan-returned': 'loan-returned.webp',
    'over-budget': 'over-budget.webp',
  },
  scenes: () => import('./scenes/index.jsx'),
};
