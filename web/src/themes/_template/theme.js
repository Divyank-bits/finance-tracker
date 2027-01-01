// Copy this folder, give it your theme's id as its name, and change what you like. Guide: ../README.md
// Only id and name are needed. Anything you delete comes from River.
export default {
  id: 'my-theme', // the same as the folder's name
  name: 'My Theme', // shown in Settings
  // preview: 'preview.webp', // a small wide picture for Settings

  // fonts: {
  //   link: 'https://fonts.googleapis.com/css2?family=Nunito:wght@400..900&display=swap',
  //   text: "'Nunito', sans-serif",
  //   heading: "'Nunito', sans-serif",
  //   headingWeight: 800,
  // },

  // words: { signIn: ['First line,', 'second line.'], loading: 'Opening…' },

  // pictures: { 'entry-saved': 'entry-saved.webp' },

  // compactMenu: true, // a narrow menu on computers too

  scenes: () => import('./scenes/index.jsx'), // delete this line to keep River's drawings
};
