# Theme designs not built in the app yet

Start here to build one of these. Nothing in this folder is part of the app: `npm run build` leaves it out, and `.claspignore` keeps it away from the old app.

| Folder | State (3 January 2027) | Start with |
|---|---|---|
| `time-loop/` | Every screen designed. On hold until the owner says "build" | `time-loop/PLAN.md` |
| `longship/` | Every screen designed. Being built from 3 January 2027 | `longship/PLAN.md` |
| `neon-nights/` | Dropped by the owner. Three Home pictures only, as a record | nothing to do |

Tools for checking any theme, in `tools/`: `shots.mjs` (pictures of the running app), `contrast.js`, `sheet.py`.

## What is in a design folder

- `PLAN.md`: rules, colours, fonts, words, picture list, numbered build steps, what moves, checks.
- `pictures/screens/`: every screen, phone and computer. **Look at these first.**
- `pictures/`: the three Home designs the owner chose from. Time Loop = A and C mixed. Longship = B and C mixed. The one not picked is a small picture only, so `home.html` cannot open it.
- `screens.html`, `screens.js`, `screens.css`, `kit.js`, `home.*`: working drawings of the screens in plain HTML. Open `screens.html?p=history` in a browser; add `&size=computer`. They need the internet for fonts. Copy sizes, colours and CSS from here.
- `scene/`: the finished pictures, and our own code (C, Python, shell) that draws them.

## Before building

- **Ask the owner before building Time Loop.** Never commit or publish unless they say so.
- **Time Loop needs a yes for one file outside its theme folder:** `web/src/screens/Home.jsx` must also pass the last months' spending to the theme (about two lines; `monthTrend` in `calc.js` already works it out). Without it, last month and the guess for next month are left out.
- **Longship still needs pictures drawn:** the food and treasure steps at full size, and a wider chest for "Saved" on a computer (now the message covers part of the chest).
- **Rules from the owner:** new folders only (`web/src/themes/<id>/`, `web/public/themes/<id>/`); everything original, nothing from any show; text contrast at least 4.5:1; no fast flashing; all motion stops with "reduce motion"; never download or generate a picture without asking.
- How themes work: [../src/themes/README.md](../src/themes/README.md). Two good examples to copy from: `vault-job` and `smoke-brass`.
- When a theme is built, delete its folder here and update [docs/HISTORY.md](../../docs/HISTORY.md).
