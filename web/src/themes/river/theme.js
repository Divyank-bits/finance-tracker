// River: the first theme, and what every other theme falls back to.
export default {
  id: 'river',
  name: 'River',
  preview: 'preview.svg',
  // its font link is in index.html, because other themes may fall back to it
  fonts: { text: "'Bricolage Grotesque', sans-serif", heading: "'Bricolage Grotesque', sans-serif", headingWeight: 800 },
  words: {
    signIn: ['Your money,', 'as a river.'],
    notInvited: 'Not your river',
    loading: 'Filling the river…',
    chartsNote: 'Where the water goes',
    spending: ['Spending by', 'category'],
    trend: 'Monthly trend',
    nothingSpent: 'Dry river bed. Nothing spent in this time.',
    invested: 'Your orchard',
    accountsNote: 'Water shows this month’s spending',
    nextCard: 'Tap or swipe to see the next card',
  },
  pictures: {},
  scenes: () => import('./scenes/index.jsx'),
};
