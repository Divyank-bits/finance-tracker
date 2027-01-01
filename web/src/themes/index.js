// Finds every theme folder by itself and loads the chosen one. Screens ask this file, never a theme folder.
// How to add a theme: README.md.
import { useSyncExternalStore } from 'react';
import { SCENES, cssName, readColours } from './names.js';
import './river/colours.css'; // also in the page's own styles, so the first paint has its colours

const DEFAULT = 'river';
const found = import.meta.glob(['./*/theme.js', '!./_template/theme.js'], { eager: true, import: 'default' });
const colourFiles = import.meta.glob(['./*/colours.css', '!./_template/colours.css'], { query: '?raw', import: 'default' });
const themes = Object.fromEntries(Object.values(found).map((theme) => [theme.id, theme]));

const pictureUrl = (theme, file) => file && `${import.meta.env.BASE_URL}themes/${theme.id}/${file}`;

/** What Settings lists: River first, then by name. */
export const themeList = Object.values(themes)
  .sort((a, b) => (b.id === DEFAULT) - (a.id === DEFAULT) || a.name.localeCompare(b.name))
  .map((theme) => ({ id: theme.id, name: theme.name, preview: pictureUrl(theme, theme.preview) }));

const coloursOf = async (id) => readColours((await colourFiles[`./${id}/colours.css`]?.()) || '');

/** A theme ready to use, with River filling in whatever it leaves out. */
export async function prepareTheme(id) {
  const theme = themes[id] || themes[DEFAULT];
  const river = themes[DEFAULT];
  const [base, own, scenes] = await Promise.all([coloursOf(DEFAULT), coloursOf(theme.id), theme.scenes ? theme.scenes() : {}]);
  const complete = SCENES.every((name) => scenes[name]);
  return {
    id: theme.id,
    compactMenu: Boolean(theme.compactMenu),
    colours: { ...base, ...own },
    fonts: { ...river.fonts, ...theme.fonts },
    words: { ...river.words, ...theme.words },
    scenes: complete ? scenes : { ...(await river.scenes()), ...scenes },
    /** The address of a picture, or undefined if this theme has none by that name. */
    picture: (slot) => pictureUrl(theme, theme.pictures?.[slot]),
  };
}

// ---- the theme in use
let current = null;
const listeners = new Set();

function dress(theme) {
  const root = document.documentElement;
  root.dataset.theme = theme.id;
  Object.entries(theme.colours).forEach(([name, value]) => root.style.setProperty(cssName(name), value));
  root.style.setProperty('--font-text', theme.fonts.text);
  root.style.setProperty('--font-heading', theme.fonts.heading);
  root.style.setProperty('--weight-heading', theme.fonts.headingWeight);
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', theme.colours.land);
  if (theme.fonts.link && !document.querySelector(`link[href="${theme.fonts.link}"]`)) {
    document.head.append(Object.assign(document.createElement('link'), { rel: 'stylesheet', href: theme.fonts.link }));
  }
}

/** Puts an already prepared theme in use. */
export function putOn(theme) {
  current = theme;
  if (typeof document !== 'undefined') dress(theme);
  listeners.forEach((tell) => tell());
}

let asked = 0;
/** Changes the theme and remembers it on this device. */
export async function chooseTheme(id) {
  asked += 1;
  const mine = asked;
  const theme = await prepareTheme(id);
  if (mine !== asked) return; // another theme was chosen while this one loaded
  putOn(theme);
  try { localStorage.setItem('theme', theme.id); } catch { /* private window: it lasts until the page closes */ }
}

/** Loads the theme chosen last time on this device, before anything is drawn. */
export async function startTheme() {
  let id = DEFAULT;
  try { id = localStorage.getItem('theme') || DEFAULT; } catch { /* private window */ }
  putOn(await prepareTheme(id).catch(() => prepareTheme(DEFAULT)));
}

const subscribe = (tell) => {
  listeners.add(tell);
  return () => listeners.delete(tell);
};
const get = () => current;
export const useTheme = () => useSyncExternalStore(subscribe, get, get);
