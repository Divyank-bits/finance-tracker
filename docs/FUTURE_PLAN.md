# Future plan

**Status: not started. To begin only after the web beta is finished, when Ankit says so.**

Written 3 January 2027, after reading the code on `firebase-app`. What is built now: [HISTORY.md](HISTORY.md). Open web beta work is in its section 7.

Outside facts (Splitwise, Google, Android) were checked on that date and can change. Check them again before starting. Sources are at the end.

**Ratings are out of 5.** Usefulness: 5 is most useful. Effort: 5 is most work. Risk: 5 is most likely to go wrong or hurt.

## Read first: things that affect several ideas

- **A good base exists.** `web/src/data/store.js` takes the saving function from outside. Saving to the phone can replace Firestore without rewriting the sums or most screens.
- **The app takes "no email" to mean "demo".** Settings, Import and Copy do this. A local-only mode needs its own flag.
- **It is built around one person's accounts.** The nine starting accounts and the bank readers use fixed account IDs. Anyone else needs a first-run setup.
- **There is no export.** Nothing can take data out of the app today.
- **Fonts come from Google's servers** (`web/index.html` and each theme). A privacy-first app should carry its own.
- **Ninja Village must be left out of anything shared.** Its pictures are of characters from a show. They are not in git, but a build on your computer includes them.

## My ideas

### 1. Android app (APK), privacy first

**The idea, in my words**
- Each user's data stays on their own phone only, not in my Firebase database.
- Options to compare: Capacitor, a PWA or a native app, local storage with encryption, and an app lock. Backup may need to ship together with this, since a lost phone would lose everything.

**Feasibility: yes.** The hard parts are a new local storage layer, encryption, moving your own data from Firestore to the phone, and Google sign-in for Drive later.

| Option | Reuses River | Privacy and lock | Verdict |
|---|---|---|---|
| **Capacitor** | Nearly all screens and themes | Real app storage, phone keystore, fingerprint lock through plugins | **Recommended** |
| PWA | All of it | The browser can clear the storage; no strong app lock | Fine for a quick trial, not for the only copy of money data |
| Native (Kotlin) | Almost nothing; screens and six themes rewritten | Best | Not worth it |

| Rating | Score | Why |
|---|---|---|
| Usefulness | 5 | Private, opens offline, and others can use it without your database |
| Effort | 4 | New storage, lock, backup, packaging and testing on phones |
| Risk | 4 | A bug or a lost phone can lose the only copy |

**Comments and suggestions**
- **Yes, ship backup with it.** At the least, version 1 needs "save an encrypted backup file" and "restore".
- The data is small, so one encrypted file (AES-GCM) is simpler than a database. Write a new file first, then swap, so a crash cannot destroy the old one. Keep the key in the Android Keystore.
- A lock screen alone is not encryption. Do both.
- Turn off or limit Android's own automatic backup. It may copy app data to Google, and a restored copy cannot be read without the key.
- Keep Firebase out of the Android build, so "nothing leaves the phone" is true and easy to show.
- Google blocks sign-in inside a web view. The current pop-up sign-in will not work in Capacitor; Drive needs a native sign-in plugin.
- Handle the phone's Back button.
- **Installing the APK:** Google is adding developer verification. It started on 30 September 2026 in Brazil, Indonesia, Singapore and Thailand, and reaches other countries in 2027 or later. A free hobbyist account allows up to 50 devices without a government ID. Check the rule for India before sharing.
- **To decide:** does the web app stay on Firebase? If it does, the phone and the web will not share data.

**Depends on:** file export and import (suggestion A), first-run account setup (B).

### 2. Statement parser builder, with sharing

**The idea, in my words**
- A "Create new parser" button: the user imports one sample statement, the app guesses the columns, the user corrects them, and the app checks amounts against the balance. One-time per bank format.
- A parser is a JSON rules file, not code. Start with Excel and CSV, then text PDFs.
- Users can share a parser with no personal data in it, and approved ones go into a built-in library in the app.
- Categories are separate: when a user corrects a category, save it as a rule for that merchant.
- Statements are processed on the phone only.

**Feasibility: yes for Excel and CSV, harder for PDF.**
- `statements.js` already finds columns by their headings. That is the start of the guesser.
- Not there yet: reading a balance column, other date orders (only day-first and year-first are read), and parsers that are not tied to a fixed account.
- PDF is the hard part. The app joins each page into one line of text, so column positions are lost. A builder needs each word's position, which pdf.js can give. Scanned PDFs are out of scope.

| Rating | Score | Why |
|---|---|---|
| Usefulness | 4 | Opens the app to any bank; less so if only you use it |
| Effort | 4 | Excel and CSV are moderate; PDF roughly doubles the work |
| Risk | 3 | A wrong parser saves wrong money figures |

**Comments and suggestions**
- The balance check is the best part of the idea: previous balance + in − out = next balance, on every row. Handle files listed newest first. Refuse to save a parser that fails it.
- Some statements (many card bills) have no running balance. Check against the statement's totals, or ask the user to confirm.
- A parser file should hold only column headings, date format, how money in and out is shown, and which rows to skip. Give it a version number.
- Do not allow free-form patterns (regular expressions) in shared files. A bad one can freeze the app.
- Before sharing, show the user the exact file. Headings can hide names or account numbers.
- No server needed for the library: people send a file or a GitHub pull request, you review it, and it ships in the next version.
- Merchant rules: today the longest keyword wins, so a new rule can lose to an older, longer one. Keep merchant rules in their own list, checked first. Never share them; UPI names are often people's names.
- Keep the present built-in readers. Move them to JSON only when the builder proves it can do the same.

**Depends on:** first-run account setup (B). Your own real statements should be tried first (already on the web beta list).

### 3. Backup to the user's own Google Drive, like WhatsApp

**The idea, in my words**
- Encrypted with a password only the user knows, restorable on a new phone or a PC.

**Feasibility: yes.** The browser's built-in encryption can do it. The hard parts are Google sign-in inside the Android app and never overwriting a good backup with a bad one.

| Rating | Score | Why |
|---|---|---|
| Usefulness | 5 | With data only on the phone, this is the safety net |
| Effort | 3 | Encrypt, upload, restore, plus sign-in setup |
| Risk | 3 | A forgotten password means the backup is gone for good |

**Comments and suggestions**
- Say clearly at setup: no password, no data. Nobody can reset it.
- Make the key from the password with a slow method (PBKDF2 or Argon2) and a random salt.
- Keep several dated copies. A fresh install must never replace the old backup with an empty one.
- It is backup, not sync. Two devices editing at once is a different, much bigger job.
- **Where in Drive:**

| | Hidden app folder (`drive.appdata`) | Normal folder (`drive.file`) |
|---|---|---|
| User can see and download it | No | Yes |
| Goes away if the app is removed from Drive | Yes | No |
| Google's rating of the permission | Non-sensitive | Non-sensitive |

  I suggest the normal folder: the file is encrypted anyway, the user can keep a copy, and idea 4 can use the same permission.
- "Restore on a PC" means the web app needs a local-only mode too.
- Prove early that a file written by the Android app can be opened by the web version (same Google Cloud project).
- Your Google sign-in screen is in "Testing" mode. Publish it before others use Drive.

**Depends on:** idea 1, and the backup file format from suggestion A.

### 4. Optional automatic entries with Google Apps Script

**The idea, in my words**
- The user adds a script to their own Google account that reads bank alert emails on a timer and saves transactions to an encrypted file in their Drive. The app imports it on open. Nothing goes through my servers.

**Feasibility: yes, with two catches.** `web/src/data/alerts.js` already reads alerts from four senders and can be reused.
- **The app cannot see the script's file by itself.** The script and the app are different Google projects. With `drive.file`, the user must pick the file once with Google's file picker. Reading all of Drive (`drive.readonly`) is a restricted permission; avoid it.
- **Apps Script has no built-in encryption.** A small library has to be bundled.

| Rating | Score | Why |
|---|---|---|
| Usefulness | 3 | Great once running, but few people will finish the setup |
| Effort | 3 | The reader exists; setup, encryption and file pickup are new |
| Risk | 4 | Reads email; banks change wording; Google shows a warning screen |

**Comments and suggestions**
- Use a key pair: the script holds only the public key, so it can write the file but never read it back. Only the app holds the private key. Random numbers need care in Apps Script.
- Keep the script simple: it saves raw rows. The app does categories and double checks on import, as statement import already does. The script then needs no account or category list.
- Each user runs their own copy. Google lists personal use as an exception to verification, but the user still sees an "unverified app" warning and must allow Gmail access. Some work accounts block this.
- Only four senders are covered. Show unread alerts so gaps are noticed.
- Your current script (`web/email/`) writes to Firestore. This is a second version of it.
- Never ship a script that sends email text anywhere.

**Depends on:** ideas 1 and 3.

### 5. Import from Splitwise and similar apps

**The idea, in my words**
- Bring in shared expenses and who owes whom, so split bills show correctly and fit the lending tracker. Check what Splitwise offers (export file, API) and whether it works without sending data through my servers.

**What Splitwise offers**
- **Export file:** "Export as spreadsheet" inside each group or friend gives a CSV. Users report it has the date, description, category, cost and currency, then a column per person with what they paid minus what they owe. There is no single export of everything. Check the columns with a real file first.
- **API:** it has expenses and friend balances, with OAuth or a personal key.
  - A web page cannot call it: it sends no browser access (CORS) headers, which I checked. An Android app can, using native requests. A web app would need a server.
  - OAuth needs an app secret that cannot safely sit inside an app. A user could paste their own API key instead.
  - Its terms say it is not for commercial or paid services, and not for apps that copy or compete with Splitwise.

**Feasibility: yes with the CSV file, with no server at all.** The hard part is not reading the file; it is the money model.

| Rating | Score | Why |
|---|---|---|
| Usefulness | 3 | High if you split often, none if you do not |
| Effort | 3 | CSV reading is easy; splits and "I owe" are new |
| Risk | 3 | Easy to count the same money twice |

**Comments and suggestions**
- **Use the CSV, not the API.**
- **You paid ₹1,000 and your share is ₹400:** the app can already say this as Expense ₹400 plus Lend ₹600. But the bank shows one ₹1,000 payment, and today's double check matches equal amounts only. It needs a "split" that keeps both parts linked to the one payment.
- **A friend paid for you:** the app has no "money I owe". The lending tracker only covers money you lent. This has to be added first.
- A settle-up in Splitwise plus the UPI payment in the bank is one event, not two.
- Remember each imported row, so importing again adds only new ones.

**Depends on:** splitting one payment (suggestion H).

## Claude's suggestions

| | Feature | Use | Effort | Risk | Why |
|---|---|---|---|---|---|
| A | Save and restore an encrypted backup file (no Google) | 5 | 2 | 1 | The promised export is missing; also moves your data to the phone app |
| B | First-run account setup; rename and hide accounts | 4 | 2 | 2 | Anyone else gets your nine accounts today |
| C | A "To check" list in History | 4 | 1 | 1 | Entries are marked, but there is no way to list them |
| D | Account balances from an opening amount | 4 | 2 | 2 | The database has the field; no screen uses it. Old transfers have no destination, so start from a recent date |
| E | Card due and bill reminders | 4 | 3 | 2 | Due dates are already worked out; phone alerts need the Android app |
| F | Repeating payments (rent, SIP, subscriptions) | 3 | 3 | 2 | Less typing, and warns about forgotten subscriptions |
| G | A budget for each category | 3 | 2 | 1 | One total budget does not show where it leaks |
| H | Split one payment into parts | 4 | 3 | 3 | Useful alone, and needed for Splitwise |
| I | Own fonts and a service worker | 3 | 2 | 2 | Opens offline and asks Google for nothing |

## All ideas ranked

Value is usefulness divided by effort. Higher means more for the work.

| Rank | Idea | Use | Effort | Risk | Value |
|---|---|---|---|---|---|
| 1 | C. "To check" list | 4 | 1 | 1 | 4.0 |
| 2 | A. Backup file | 5 | 2 | 1 | 2.5 |
| 3 | B. First-run account setup | 4 | 2 | 2 | 2.0 |
| 3 | D. Account balances | 4 | 2 | 2 | 2.0 |
| 5 | 3. Drive backup | 5 | 3 | 3 | 1.7 |
| 6 | G. Category budgets | 3 | 2 | 1 | 1.5 |
| 6 | I. Own fonts, offline | 3 | 2 | 2 | 1.5 |
| 8 | H. Split a payment | 4 | 3 | 3 | 1.3 |
| 8 | E. Reminders | 4 | 3 | 2 | 1.3 |
| 10 | 1. Android app | 5 | 4 | 4 | 1.25 |
| 11 | F. Repeating payments | 3 | 3 | 2 | 1.0 |
| 11 | 4. Email entries by script | 3 | 3 | 4 | 1.0 |
| 11 | 5. Splitwise import | 3 | 3 | 3 | 1.0 |
| 11 | 2. Parser builder | 4 | 4 | 3 | 1.0 |

## Suggested order

The order follows what depends on what, not only the ranking.

1. **Finish the web beta.**
2. **Small wins:** C, then A.
3. **Get ready for others:** B and I.
4. **Android app (1)**, with the backup file from A built in.
5. **Drive backup (3).**
6. **Parser builder (2):** Excel and CSV, then sharing, then PDF.
7. **Splits (H), then Splitwise (5).**
8. **Email entries (4),** last: the most setup for the fewest users.

D, E, F and G can go in between whenever wanted.

## To decide before starting

- Who is this for: only you, friends, or the public? It changes how much of ideas 2, 4 and 5 is worth building, and the Google, Splitwise and Android rules that apply.
- Does the web app stay on Firebase, or become local-only like the phone app?

## Sources

- [Splitwise API documentation and terms](https://dev.splitwise.com/)
- [Splitwise: exporting to a spreadsheet](https://splitwise.uservoice.com/knowledgebase/articles/88333-how-do-i-export-my-transactions-to-a-spreadsheet-o)
- [Google: restricted scope verification and its exceptions](https://developers.google.com/identity/protocols/oauth2/production-readiness/restricted-scope-verification)
- [Google Drive: which permissions (scopes) do what](https://developers.google.com/workspace/drive/api/guides/api-specific-auth)
- [Google Drive: the hidden app folder](https://developers.google.com/workspace/drive/api/guides/appdata)
- [Google: sign-in is blocked in embedded web views](https://developers.googleblog.com/2021/06/upcoming-security-changes-to-googles-oauth-2.0-authorization-endpoint.html)
- [Android developer verification](https://developer.android.com/developer-verification)
