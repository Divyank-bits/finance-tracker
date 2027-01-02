// Pictures of the running app, for checking a theme. Needs Google Chrome, Node 22 and `npm run dev`.
//   THEME=longship node shots.mjs <outdir> phone|small|tablet|computer|big "home" "history" "charts@@<javascript to run first>"
// Settings (environment): THEME, WAIT (ms before the picture), AFTER (ms after the javascript), PRE (name prefix),
// EMPTY=1 (no entries), STILL=1 (reduce motion), SLOW=4 (slower phone, prints frames a second), BASE (another address).
// "contrast" as the javascript measures every text against the plain colour behind it.
import { spawn } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';

const [out, size, ...pages] = process.argv.slice(2);
mkdirSync(out, { recursive: true });
const { THEME = 'river', WAIT = 4500, AFTER = 700, PRE = '', EMPTY, STILL, SLOW, BASE = 'http://localhost:5173/' } = process.env;
const [W, H, k] = { phone: [390, 844, 2], small: [360, 640, 2], tablet: [820, 1180, 1], computer: [1280, 800, 1.5], big: [1920, 1080, 1] }[size];
const port = 9300 + Math.floor(Math.random() * 600), profile = `${out}/chrome-${port}`, at = `http://127.0.0.1:${port}/json`;
const chrome = spawn('google-chrome', ['--headless=new', `--remote-debugging-port=${port}`, `--user-data-dir=${profile}`, '--hide-scrollbars', ...(STILL ? ['--force-prefers-reduced-motion'] : []), 'about:blank'], { stdio: 'ignore' });
const wait = (ms) => new Promise((r) => setTimeout(r, +ms));
for (let i = 0, ok; i < 50 && !ok; i++) { await wait(200); ok = await fetch(`${at}/version`).then((r) => r.ok, () => false); }

for (const [n, spec] of pages.entries()) {
  const [page, script] = spec.split('@@');
  const js = script === 'contrast' ? readFileSync(new URL('./contrast.js', import.meta.url), 'utf8') : script;
  const tab = await fetch(`${at}/new?about:blank`, { method: 'PUT' }).then((r) => r.json());
  const ws = new WebSocket(tab.webSocketDebuggerUrl);
  await new Promise((r) => { ws.onopen = r; });
  let id = 0; const calls = new Map(), errors = [];
  ws.onmessage = ({ data }) => {
    const m = JSON.parse(data);
    if (m.id) calls.get(m.id)?.(m.result);
    if (m.method === 'Runtime.exceptionThrown') errors.push(m.params.exceptionDetails.exception?.description?.slice(0, 250));
    if (m.method === 'Runtime.consoleAPICalled' && m.params.type === 'error') errors.push(m.params.args.map((a) => a.value || a.description).join(' ').slice(0, 250));
  };
  const send = (method, params = {}) => new Promise((r) => { calls.set(++id, r); ws.send(JSON.stringify({ id, method, params })); });
  const run = (expression) => send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
  await send('Page.bringToFront'); await send('Runtime.enable'); await send('Page.enable');
  await send('Emulation.setDeviceMetricsOverride', { width: W, height: H, deviceScaleFactor: k, mobile: W < 700 });
  await send('Page.addScriptToEvaluateOnNewDocument', { source: `try{localStorage.setItem('theme','${THEME}');sessionStorage.setItem('river-signed-in','${page === 'signin' ? 'no' : 'yes'}')}catch{}` });
  await send('Page.navigate', { url: `${BASE}?demo${EMPTY ? '=empty' : ''}#${page === 'signin' ? 'home' : page}` });
  await wait(WAIT);
  if (js) {
    const r = await run(js);
    if (r?.exceptionDetails) console.log(page, 'SCRIPT FAILED', r.exceptionDetails.exception?.description?.slice(0, 200));
    else if (r?.result?.value !== undefined) console.log(size, page, typeof r.result.value === 'string' ? r.result.value : JSON.stringify(r.result.value));
    await wait(AFTER);
  }
  if (SLOW) {
    await send('Emulation.setCPUThrottlingRate', { rate: +SLOW });
    const r = await run('new Promise(r=>{let n=0;const t=performance.now(),f=()=>{n++;performance.now()-t<3000?requestAnimationFrame(f):r(Math.round(n/3))};f()})');
    console.log(THEME, size, page, 'frames a second:', r.result.value);
  }
  const { data } = await send('Page.captureScreenshot', { format: 'png' });
  writeFileSync(`${out}/${PRE}${size}-${page.replace('/', '_')}${js ? n : ''}.png`, Buffer.from(data, 'base64'));
  if (errors.length) console.log(size, page, 'ERRORS', errors);
  ws.close(); await fetch(`${at}/close/${tab.id}`);
}
chrome.kill(); await wait(300); rmSync(profile, { recursive: true, force: true });
