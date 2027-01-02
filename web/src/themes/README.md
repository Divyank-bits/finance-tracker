# Themes

A theme changes how the app looks, never what it does. Each theme is one folder here and, if it has pictures, one folder in `web/public/themes/`. No other file changes: the app finds the folder, and Settings lists it.

Want Claude to make one for you? Use the ready prompt in [docs/NEW_THEME_PROMPT.md](../../../docs/NEW_THEME_PROMPT.md).

## Add a theme

1. Copy `_template` and name the copy with your theme's id, in small letters with dashes: `my-theme`.
2. In `theme.js`, set `id` (the same as the folder's name) and `name` (shown in Settings).
3. In `scenes/scenes.css`, change `my-theme` to your id.
4. Change the colours in `colours.css`.
5. Put pictures, if any, in `web/public/themes/<id>/` and name them in `theme.js`.
6. In `web`, run `npm run dev`, open `http://localhost:5173/?demo` and choose your theme in Settings. Made-up data, no sign in.
7. Run `npm test`. It checks every theme.

You can stop after any step. What you leave out comes from River.

## What is in a folder

| File | What it holds |
|---|---|
| `theme.js` | Name, fonts, words, picture names. All allowed keys: `KEYS` in `names.js` |
| `colours.css` | Colours. All names: `river/colours.css` |
| `scenes/index.jsx` | The parts your theme draws itself |

**Words** you may change are in `river/theme.js`.

**Pictures.** `preview` is shown in Settings (about 400 × 180). These five appear at special moments: `entry-saved`, `nothing-found`, `statement-read`, `loan-returned`, `over-budget` (about 400 × 530, see-through background). Name any others as you like and use them in your scenes. Keep each under 200 KB. Only add pictures you may share.

## Scenes

Each scene is a React component. Change one or all. River's are the working examples.

| Name | What it gets |
|---|---|
| `Screen` | `page, kind, title, note, onBack, children`. Put `children` in `<div className={`scroll ${kind} ${page}-page`}>` |
| `Home` | `home` (the month's sums), `month`, `accounts` (up to four `[name, paise]`), ready-made `tiles`, `categories`, `latest`; `spent` is an amount just added, or null: show it, then call `onSpentShown()` |
| `Add` | `title, note`, ready-made `check, types, choices, form`, and `amount`: `paise, inward, saving, from, to, input`. Spread `input` on your own `<input>` |
| `DaySign` | `name, first, bend, delay`. `bend` is 1 or -1 by turns |
| `Entry` | `paise, inward, bend, delay, children`. `children` is the entry itself |
| `HistoryEnd` | `bend` |
| `SpendingChart` | `parts` (`[name, paise]`, biggest first), `total` |
| `AccountBar`, `Plant` | `share` (0 to 1), `index` |
| `CardRack` | `cards` (`id, name, spent`), `top`, `onPick(index)` |
| `ImportPicture` | `open` (a file is over it), `files` (names to show) |
| `BudgetGauge` | `value` (0 to 100), `onChange`, `label` |
| `AccountLevel` | `share, paise` |
| `LoanMark` | `paid` |
| `SignIn`, `Waiting` | `children` |
| `Brand` | `compact` |

Useful in any scene:

- `useTheme()` from `../../index.js`: `colours`, `words`, `picture('name')`.
- `Picture` and `Moment` from `../../../ui/parts.jsx`. If a file is missing, they show a box with its name.
- `useContext(Stage)` from the same file: `wide`, `width`, `height`, `mainWidth`. A phone is always 390 wide and scaled to fit.
- `rupees(paise)` from `../../../data/calc.js`. Amounts are whole paise.

## Rules

- Looks only. Every button, number and field stays.
- Screens never ask which theme is on and never import from a theme folder. One theme never imports from another.
- Start every CSS rule with `[data-theme='<id>']`. Start every `@keyframes` name with your id too. Styles stay loaded after another theme is chosen.
- Text must be easy to read: contrast 4.5 to 1 or more, and numbers on a plain colour, never straight on a picture.
- Movement plays once. Only slow things, like water or lights, may go on. All of it stops when the phone asks for less motion.
- Don't read files or call the internet from a theme, apart from its font link.
