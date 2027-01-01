// Checks every theme folder, and opens every screen in every theme.
import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { createElement } from 'react';
import { renderToString } from 'react-dom/server';
import { createServer } from 'vite';
import { KEYS, MOMENTS, SCENES, readColours } from '../src/themes/names.js';

const root = fileURLToPath(new URL('..', import.meta.url));
const folder = `${root}src/themes/`;
const ids = readdirSync(folder, { withFileTypes: true }).filter((f) => f.isDirectory() && f.name !== '_template').map((f) => f.name);
const coloursOf = (id) => (existsSync(`${folder}${id}/colours.css`) ? readColours(readFileSync(`${folder}${id}/colours.css`, 'utf8')) : {});
const river = coloursOf('river');
const unknown = (names, allowed) => names.filter((name) => !allowed.includes(name));

const PAGES = ['home', 'history', 'add', 'charts', 'cards', 'import', 'categories', 'summary', 'settings', 'copy'];
const SIZES = { phone: [390, 844], computer: [1280, 800] };

let server, App, themes;
before(async () => {
  // just enough of a browser for the first drawing of a screen
  const storage = () => ({ getItem: (key) => (key === 'river-signed-in' ? globalThis.signedIn : null), setItem() {} });
  Object.assign(globalThis, {
    window: globalThis, location: { search: '?demo', hash: '' }, localStorage: storage(), sessionStorage: storage(),
    innerWidth: 390, innerHeight: 844, devicePixelRatio: 1, addEventListener() {}, removeEventListener() {},
    matchMedia: () => ({ matches: false, addEventListener() {}, removeEventListener() {} }),
  });
  server = await createServer({ root, logLevel: 'error', appType: 'custom', server: { middlewareMode: true, hmr: false, ws: false, watch: null }, optimizeDeps: { noDiscovery: true } });
  themes = await server.ssrLoadModule('/src/themes/index.js');
  App = (await server.ssrLoadModule('/src/App.jsx')).default;
});
after(() => server?.close());

function open(page, [width, height], signedIn = 'yes') {
  Object.assign(globalThis, { innerWidth: width, innerHeight: height, signedIn });
  globalThis.location.hash = `#${page}`;
  return renderToString(createElement(App));
}

test('Settings lists every theme folder', () => {
  assert.deepEqual(themes.themeList.map((t) => t.id).sort(), [...ids].sort());
  assert.equal(themes.themeList[0].id, 'river');
});

for (const id of [...ids, '_template']) {
  test(`${id}: its names are ones the app knows`, async () => {
    const { default: theme } = await server.ssrLoadModule(`/src/themes/${id}/theme.js`);
    if (id !== '_template') assert.equal(theme.id, id, 'id must be the same as the folder');
    assert.ok(theme.name, 'a theme needs a name');
    assert.deepEqual(unknown(Object.keys(theme), KEYS), [], 'theme.js');
    assert.deepEqual(unknown(Object.keys(coloursOf(id)), Object.keys(river)), [], 'colours.css');
    const { default: base } = await server.ssrLoadModule('/src/themes/river/theme.js');
    assert.deepEqual(unknown(Object.keys(theme.words || {}), Object.keys(base.words)), [], 'words');
    const scenes = theme.scenes ? Object.keys(await theme.scenes()) : [];
    assert.deepEqual(unknown(scenes, SCENES), [], 'scenes');
    if (id === 'river') assert.deepEqual(unknown(SCENES, scenes), [], 'River must draw everything');
  });

  test(`${id}: text is easy to read`, () => {
    const colours = { ...river, ...coloursOf(id) };
    const light = (hex) => {
      const [r, g, b] = [1, 3, 5].map((at) => parseInt(hex.slice(at, at + 2), 16) / 255).map((c) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
      return 0.2126 * r + 0.7152 * g + 0.0722 * b;
    };
    const pairs = [['ink', 'card'], ['ink', 'paper'], ['ink', 'land'], ['ink', 'row'], ['soft', 'card'], ['soft', 'land'], ['heading', 'card'], ['onButton', 'button'], ['onChosen', 'chosen'], ['onMenu', 'menu'], ['onMenuChosen', 'menuChosen'], ['onAdd', 'add'], ['onWater', 'water'], ['onToast', 'toast'], ['toastSoft', 'toast'], ['moneyIn', 'card'], ['moneyIn', 'row'], ['spentMore', 'card'], ['ink', 'owed'], ['ink', 'paid']];
    const poor = pairs.map(([text, back]) => {
      const [a, b] = [light(colours[text]), light(colours[back])].sort((x, y) => y - x);
      return [text, back, Math.round(((a + 0.05) / (b + 0.05)) * 100) / 100];
    }).filter(([, , contrast]) => contrast < 4.5);
    assert.deepEqual(poor, []);
  });
}

for (const id of ids) {
  test(`${id}: every screen opens, with and without its pictures`, async () => {
    const theme = await themes.prepareTheme(id);
    for (const ready of [theme, { ...theme, picture: () => undefined }]) {
      themes.putOn(ready);
      for (const size of Object.values(SIZES)) {
        for (const page of PAGES) assert.match(open(page, size), /<main/, page);
        assert.match(open('home', size, 'no'), /Open the demo/);
      }
    }
  });
}

test('no screen or shared part knows a theme by name, and no theme uses another', () => {
  const files = readdirSync(`${root}src`, { recursive: true, withFileTypes: true }).filter((f) => f.isFile() && /\.(jsx?|css)$/.test(f.name));
  for (const file of files) {
    const path = `${file.parentPath}/${file.name}`.slice(`${root}src/`.length);
    if (path === 'themes/index.js' || path.startsWith('themes/_template/')) continue;
    const inside = ids.find((id) => path.startsWith(`themes/${id}/`));
    const text = readFileSync(`${root}src/${path}`, 'utf8');
    ids.filter((id) => id !== inside).forEach((id) => {
      assert.ok(!text.includes(`themes/${id}`) && !text.includes(`../${id}/`) && !text.includes(`data-theme='${id}'`), `${path} names ${id}`);
    });
  }
});

test('moments have known names', () => {
  const used = readdirSync(`${root}src/screens`).flatMap((f) => [...readFileSync(`${root}src/screens/${f}`, 'utf8').matchAll(/(?:Moment name=|picture: )["']([a-z-]+)["']/g)].map((m) => m[1]));
  assert.deepEqual(unknown(used, MOMENTS), []);
});
