# Finance tracker: history

Read this first to catch up. Last updated: 3 January 2027.

Written from the git history of all branches, the Markdown files and the code. Where these do not show something, it says so.
Lines marked **(from chat)** come from a chat with the owner, not from the repo.
This repo is public: never put emails, keys, user IDs, Sheet IDs or money data in this file.

## Where things stand

| | Old app | River |
|---|---|---|
| Built with | Google Apps Script and a Google Sheet | React and Firebase, in `web/` |
| Branch | `main` | `firebase-app` |
| Goes live by | Pushing to `main` | `npm run deploy` in `web/` |
| State | Still the one to keep working | Built, published 1 January 2027, not switched to yet |

Other branches: `feat/monthly-account-summary` and `feat/speed-and-private-access`. Both are already part of `main`.

Future ideas, assessed but not started (3 January 2027): [FUTURE_PLAN.md](FUTURE_PLAN.md). The current focus is the web beta.

## 1. The original app

A personal money tracker, started 1 May 2026. A Google Apps Script web app with a Google Sheet as its database.

- **Screens:** Dashboard, Add, History, Charts, Import, Settings, and Monthly Summary by Account (added 31 December 2026).
- **Entry types:** Expense, Income, Transfer, Cashback, Investment, Lend, Recover.
- **Accounts at the start:** HDFC Bank, Union Bank, SBI, Sapphiro (ICICI), Millennia (HDFC), Amazon (ICICI), Amazon Pay, UPI Lite, Cash.
- **Default budget:** ₹70,000 a month, changeable in Settings.
- **Sheet tabs named in the code:** Transactions, Credit Card Tracker, Monthly Summary, Category Summary, Budget Settings, Keyword Mapping, Categories, Lending Tracker, Accounts.
- **Auto category:** a keyword in the description picks the category.
- **Import:**
  - PDF: Union, HDFC Bank, SBI, Millennia, Sapphiro, Amazon ICICI, Amazon Pay.
  - Excel or CSV: HDFC Bank, SBI, Sapphiro.
  - BHIM page (HTML): Union, UPI Lite.
  - PDFs and the SBI Excel file can have a password.
- **Files:** `Code.js` (server), `Index.html`, `Scripts.html`, `Styles.html`, and one `.html` file per page.
- **Last changes (31 December 2026):** only the owner's account can open it, faster loading, and the monthly summary by account.

## 2. The move to River

**Goal, as written in [FIREBASE_PLAN.md](../FIREBASE_PLAN.md):** the same money tracker with the "River" design on Firebase, and later bank emails adding entries by themselves. The repo records no fuller reason than this.

The old app was left as it was. River is a rebuild on branch `firebase-app`, in the new folder `web/`.

| Plan step | State in the repo |
|---|---|
| 1. Firebase setup | Done, 31 December 2026 |
| 2. App with made-up data | Done, 31 December 2026 |
| 3. Database and Google sign-in | Done, 31 December 2026 |
| 4. Old features and statement import | Built 1 January 2027, not tried with real statements |
| 5. Copy the data | Done 1 January 2027 |
| 6. Put online | Published 1 January 2027, not tried on a phone |
| 7. Bank emails | Code written; the plan says not set up yet. Project created but never run **(from chat)** |
| 8. Switch | Not started |

**Data copy.** 1,515 entries went from the Sheet to Firestore, the same number as the Sheet. The Sheet was only read.

- Done in River: Settings → Copy from Old Sheet, using the Sheet downloaded as `.xlsx`.
- Possible doubles are kept and marked "To check", to be decided later.
- The Sheet had no Lending Tracker tab, so the lending list started empty.
- Running the copy again adds only new rows.
- "Amazon Pay" and "Amazon Pay Wallet" became one account.
- Old transfers have no destination account.

## 3. Features as they stand (River)

### Screens

| Screen | What it does |
|---|---|
| Sign in | Google sign-in for invited accounts only, and "Try the demo" |
| Home | Month's spending against the budget, days left, cashback, invested, money lent, top categories, latest entries. The theme draws it |
| Add / Edit | All seven types; account, category, date, description, note; person and due date for Lend; pick the loan for Recover; Undo; hold to delete |
| History | Search; filter by month, year, account, type; totals; swipe a row to edit or delete; 100 rows at a time |
| Charts | By category and by account for a month, 3 months, 6 months, year or all; 6-month spending trend; 6-month investments |
| Settings | Monthly budget, theme, add an account, lending tracker with "Mark returned", sign out, and links to the pages below |
| Monthly summary | Months against accounts for a year: money in, money out, entry count, last entry |
| Credit cards | Add and edit: name, last 4 digits, limit, statement day, due day, reward points. Shows spending, due date, last payment, cashback |
| Categories | Add, edit, hide; icon and keywords |
| Import | Bank statements (below) |
| Copy from Old Sheet | The one-time data copy |

Also: one layout for phone and computer (side menu on wide screens); the page is kept in the address, so the Back button works; entries are kept on the device, so they show at once and changes made offline are sent later; there is a web manifest and icons for the home screen. There is no service worker, so the repo does not show that the page itself opens without internet.

The "Running low" alert starts at 80% of the budget.

### Statement import

| Account | Files |
|---|---|
| HDFC Bank | PDF, Excel or CSV |
| SBI | PDF, Excel or CSV |
| Union Bank | PDF, BHIM page (HTML) |
| UPI Lite | BHIM page (HTML) |
| Millennia (HDFC) card | PDF |
| Sapphiro (ICICI) card | PDF, Excel or CSV |
| Amazon (ICICI) card | PDF |
| Amazon Pay | PDF of the transactions page |

- The file is read on the device. It is not uploaded, and the password is not kept. Limit 20 MB.
- **Password-locked:** PDF, and `.xlsx` with the usual modern lock. An old `.xls` with a password must be saved without one first.
- **Check step:** guesses type and category, leaves already-added rows unticked, offers to join two halves of a transfer between your own accounts, and marks guesses "To check".
- GPay is not included.
- Tested only with made-up files that imitate each bank.

### Bank email alerts

A separate Apps Script in `web/email/`. Setup steps are in [its README](../web/email/README.md).

- Reads alerts from HDFC, ICICI credit card, SBI Card and SBI savings. Union Bank had sent none.
- Every 10 minutes it looks at the last 3 days of Gmail (read only) and adds entries marked "To check".
- A card is matched by its last four digits (set them in Credit cards).
- For SBI savings, only the "credit" wording had been seen.
- Tested with made-up emails and pretend Google services only.
- The repo says it is not set up. The repo cannot show the state of the Apps Script project itself.
- **(from chat)** As of 3 January 2027 the project has been created in Apps Script but never run, so nothing has been approved and no entries come from email. Next: run `preview`, approve, then run `start`. The owner chose to leave this for later.

### Demo

- `?demo` runs on made-up data with no account. `?demo=empty` starts with no entries.
- The sign-in page has "Try the demo". Changes are lost on reload.
- In the demo, Import has "Try with a sample".
- Without `web/.env.local`, the whole app runs as the demo.

## 4. Themes

A theme changes looks only, never what the app does.

| Theme | State | Notes |
|---|---|---|
| River | Committed (built as the app's design on 1 January 2027, made a theme the same day) | Default. Every other theme falls back to it |
| Ninja Village | Committed 1 January 2027 | Its pictures are **not in git**; they sit in `web/public/themes/ninja-village/` on the owner's computer |
| Realm Map | Committed 1 January 2027 | Pictures drawn by our own code; one letter uses the Grenze font (licence beside it) |
| The Vault Job | Committed 1 January 2027 | Story, places and pictures are our own |
| Smoke & Brass | Built 2 January 2027; published and committed 3 January 2027 | A foggy works street; ten lamps show the budget left. Pictures drawn by our own code |

**Tried and dropped: Neon Nights.** The repo has no code or commit for it, so it does not show why it was dropped. **(from chat)** The owner dropped it because it was "not looking cool".

Pictures of its three Home designs are kept in [web/design/neon-nights/](../web/design/neon-nights/) as a record.

**Designed, not built.** Both have every screen drawn and a step-by-step build plan, saved in [web/design/](../web/design/README.md). On 3 January 2027 the owner said to build Longship next; Time Loop stays on hold **(from chat)**.

| Theme | Idea | Style picked | Before building |
|---|---|---|---|
| [Time Loop](../web/design/time-loop/PLAN.md) | A rainy forest and old clocks: the hand shows days gone, the ring shows money left | A (moon clock) and C (wheels in moss) mixed | Needs a yes for about two lines in `web/src/screens/Home.jsx`, so the theme also gets the last months' spending |
| [Longship](../web/design/longship/PLAN.md) | A voyage on a cold northern sea: barrels of food are the budget left, the chest is money saved | B (oil painting) and C (on deck at night) mixed | Some pictures still to draw: food and treasure steps at full size, and a wider chest |

### How the theme system is organised

- `web/src/themes/<id>/`: `theme.js` (name, fonts, words, picture names), `colours.css`, `scenes/` (the parts the theme draws itself).
- `web/public/themes/<id>/`: its pictures.
- `web/src/themes/index.js` finds every folder by itself, loads the chosen one when needed, and fills anything missing from River. The choice is kept on the device.
- `web/src/themes/names.js` lists every allowed name (scenes, special moments, `theme.js` keys).
- Screens never ask which theme is on. A missing picture shows a labelled box.

### Add a theme

Full guide: [web/src/themes/README.md](../web/src/themes/README.md). A ready prompt to give Claude, with all the rules and a checklist: [NEW_THEME_PROMPT.md](NEW_THEME_PROMPT.md). In short:

1. Copy `web/src/themes/_template` to a folder named with your theme's id.
2. Set `id` and `name` in `theme.js`; change the id in `scenes/scenes.css`.
3. Change `colours.css`; add scenes and pictures as you like.
4. Try it at `http://localhost:5173/?demo`, choose it in Settings.
5. Run `npm test`. It checks names, text contrast, that every screen opens with and without pictures, and that no screen names a theme.

No other file needs to change.

## 5. Architecture

### Folders

```
Code.js, *.html, appsscript.json   old Apps Script app
.github/workflows/deploy.yml       deploys the old app
web/
  src/App.jsx          sign-in, demo, page routing
  src/screens/         one file per screen
  src/data/            data, sums, import, email parsing
  src/themes/          themes
  src/ui/              shared parts and styles
  src/reactbits/       animated pieces from React Bits (own licence file)
  public/              icons, manifest, theme pictures
  email/               bank email Apps Script
  design/              theme designs not built yet (not part of the app)
  test/                tests
DATABASE_DESIGN.md, FIREBASE_PLAN.md
docs/                  this file, the future plan, the prompt for a new theme
```

Libraries (see `web/package.json`): React 19, Vite 8, Firebase 13, Motion, pdfjs-dist, xlsx (SheetJS).

### Main files in `web/src/data/`

| File | Does |
|---|---|
| `store.js` | Holds the data and the rules for changing it |
| `cloud.js` | Keeps the store and Firestore in step |
| `firebase.js` | Sign-in, sign-out, database connection |
| `calc.js` | All totals and sums |
| `constants.js` | Types, starting accounts and categories, keywords |
| `statements.js`, `readFile.js`, `officeDecrypt.js` | Read statement files, including locked ones |
| `review.js` | Type, category, doubles and transfers for imported rows |
| `sheetCopy.js` | Copy from the old Sheet |
| `alerts.js` | Turns a bank email into an entry |
| `sample.js` | Made-up data for the demo |

### How data flows

1. A screen calls the store (add, change, delete).
2. The store updates at once and hands the changed records to `cloud.js`, which writes them to Firestore (later, if offline).
3. Firestore changes come back into the store, and the screens redraw.
4. After the first load, only entries changed since last time are asked for.

In the demo there is no database: the store starts from `sample.js`.

### Where data is stored

- **River:** Cloud Firestore (Mumbai), project `finance-tracker-494218`, free Spark plan, under `users/{user id}/`: `transactions`, `accounts`, `categories`, `lending`, `settings`. Layout: [DATABASE_DESIGN.md](../DATABASE_DESIGN.md).
- **On the device:** Firestore's offline copy (removed at sign-out) and the chosen theme.
- **Old app:** the Google Sheet.
- **Security rules** are only in the Firebase console, not in the repo, because they contain an email address.

### Tests, build, deploy

Run these in `web/`:

```
npm install
npm run dev           # http://localhost:5173  (add ?demo for made-up data)
npm test
npm run build
npm run build:email   # makes email/dist/Code.js
npm run deploy        # build, then publish to Firebase Hosting only
```

- Real sign-in needs `web/.env.local` (not in git; names are in `web/.env.example`).
- Live address: https://finance-tracker-494218.web.app
- **Checked on 3 January 2027** (Node 22, with Smoke & Brass in the folder): 54 tests pass, and both builds work. Without that uncommitted theme there are 3 fewer tests.
- **Old app:** pushing to `main` runs `clasp push --force` through GitHub Actions. By hand: the same command. `setupSpreadsheet()` is run once, for a first setup only.

## 6. Decisions and why

| Decision | Why (as the repo says it) |
|---|---|
| Rebuild in `web/` on its own branch; leave `main` alone | The old app must keep working until the switch, and pushing to `main` deploys it |
| `web/` is listed in `.claspignore` | So the old deploy does not upload River to Apps Script |
| No money data, statements, keys or database rules in git | The repo is public |
| Money is whole paise | No rounding errors |
| Totals and loan status are worked out, not stored | They cannot drift, and part payments work |
| Names stored once; entries point to IDs | One place to keep a name |
| Delete only marks a record | Other devices learn about it, and Undo is easy |
| Entries with a bank reference get a fixed ID | The same payment cannot be saved twice |
| Same counting rules as the old app | The owner had reviewed them |
| Statements are read on the device | The file is not uploaded |
| Email script stays on its own default Google Cloud project | Linking it to the Firebase project would expire its sign-in every 7 days |
| Free Spark plan | No card |
| A theme is looks only, one folder each | Adding one should not change the rest of the app |

Not recorded: why Firebase and React were picked over other tools, and why Ninja Village pictures are kept out of git.

## 7. Known issues and unfinished work

**To do**
- Try each real bank statement: number of entries, totals, money in against money out.
- Try River on a phone.
- Run and prove the bank email script (also check the banks' real emails give enough). See the bank email section.
- Decide on the possible doubles marked "To check".
- Step 8, switch. First copy any entries added to the Sheet after 1 January 2027.
- Longship is being built. Time Loop is designed and on hold (see section 4).
- `web/design/` is about 27 MB, nearly all pictures. Delete a theme's folder there once it is built.

**In the design but not in the app**
- An "Export my data" button. There is no automatic backup on the free plan.
- A way to type each account's opening amount, so balances are not shown.
- A way to change the 80% alert level.

**Watch out**
- `npm run deploy` publishes whatever is in the folder, including uncommitted themes and the Ninja Village pictures that git ignores.
- A fresh clone has no Ninja Village pictures, so that theme shows empty boxes.
- The main JavaScript file is about 1.1 MB, and the build warns about it.
- Settings can add a bank account but not rename or remove one.

**Old notes**
- `CLAUDE.md` describes only the old app, as two files; there are more now.
- `README.md` mentions only the Apps Script app.
- `FIREBASE_PLAN.md` step 2 still says "not committed".

## 8. Timeline

From the commits. Nothing is shown for gaps between these dates.

| Date | Main changes | Commits |
|---|---|---|
| 1 May 2026 | First version; auto deploy to Apps Script; Charts tab; category filter; investment trend and import screen | `14731bd` to `4f4510c` |
| 2 May 2026 | New categories; page split into files; history filter; Amazon Pay and Sapphiro PDF readers; chart filters; lend recovery | `b0a91b2` to `669d832` |
| 5 May 2026 | SBI import; category icons and types from the Sheet | `4e49dd0` to `738e9fb` |
| 6 May 2026 | Cashback tracking removed; investment return categories | `fb281da`, `d004501` |
| 9–10 May 2026 | All-time lending; month and all-time chart filters; savings card | `a329f1a`, `de482a0` |
| 15 May 2026 | Old monthly summary removed | `fc1419a` |
| 11 July 2026 | Delete and edit entries, filters, design changes | `4c3b1de` to `6e8d93d` |
| 21 August 2026 | Add account, SBI reader, credit and debit fix | `096064e`, `5896c9d` |
| 31 December 2026 | Monthly summary by account; app made private and faster | `c8b04c4`, `545388a` |
| 1 January 2027 | River added: screens, database, import, Sheet copy, email script | `8958442` |
| 1 January 2027 | Theme system, Ninja Village, Realm Map, demo button | `d5232b3` |
| 1 January 2027 | The Vault Job theme | `1a50cfe` |
| 3 January 2027 | Smoke & Brass theme published; history, future plan, new-theme prompt and the designs of Time Loop and Longship added | the commit after `1a50cfe` |
