# Plan: move the finance tracker to Firebase

## Goal
The same money tracker, with the **River** design, on Firebase. Later, bank emails add entries by themselves.
Your current app keeps working until you say "switch".

## Stack
| Part | Tool |
|---|---|
| Screens | React with Vite |
| Animations | React Bits and Motion |
| Database | Cloud Firestore |
| Login | Firebase Authentication (Google) |
| Hosting | Firebase Hosting |
| Email entries | Google Apps Script |

## Where the code goes
- Same repo, new branch `firebase-app`, new folder `web/`.
- `main` is not touched. Pushing to `main` still updates your old app.
- Before this is ever merged, `web/` must be added to `.claspignore`, or the old deploy would upload it to Apps Script.
- The repo is public, so no real money data, statements or secret keys go into it.

## Steps

### 1. Firebase setup (done, 31 December 2026)
- Project: the existing **Finance Tracker** (`finance-tracker-494218`), free Spark plan, no card.
- Database: Firestore in Mumbai, started locked.
- Google sign-in: on. It added its own login entry; the Apps Script one is unchanged.
- Rules: only invited accounts can read or write, each inside its own folder (a second account was added 1 January 2027, in the rules and as a Google test user). Checked: a read without sign-in is refused.
- Web app registered as "Finance Tracker web". Its settings are in Firebase under Project settings.
- The rules contain your email, so they are not copied into this public repo.
- Database layout: see [DATABASE_DESIGN.md](DATABASE_DESIGN.md).

### 2. Build the River app with made-up data (done, 31 December 2026)
On branch `firebase-app`, folder `web/`, not committed. Run `npm run dev` in `web/`, tests with `npm test`.
The Firebase package is not installed yet; step 3 adds it. Statement files are not read yet; step 4 adds that.

- Rebuild the preview screens as real code: Home, History, Add, Charts, Settings.
- Add the screens the preview does not have: sign-in, monthly summary, statement import and its review list.

### 3. Connect the database (done 31 December 2026)
The app settings are in `web/.env.local` (not in Git; `web/.env.example` shows the names). `?demo` in the address runs made-up data.
Checked in Firebase's rules simulator: another email is refused, yours is allowed. Real sign-in, saving and deleting an entry work.

- Sign-in, then saving, editing and deleting entries.
- Check that another Google account cannot read anything.

Also done before step 4: one responsive layout (side menu and columns on tablet and computer, the phone layout on phones), the bottom menu restyled to match River, click sparks removed.

### 4. Move the features from the old app (built 1 January 2027, not yet tried with real statements)
Statement import reads PDF (also password-locked), Excel (also password-locked .xlsx), CSV and the BHIM page, all on your device.
It was tested only with made-up files that imitate each bank, so each real statement still has to be tried: check the number of entries, the totals, and money in against money out.
GPay is not included (the old app's import screen did not offer it). An old-style .xls with a password has to be saved without one first.
Cards and categories with their keywords have their own pages under Settings. Existing data gets the old app's keywords at the next sign-in.

- Totals, budget, charts and monthly summary by account.
- Lending tracker (the new app also lets you mark money as returned).
- Credit cards, accounts, categories and auto-category keywords.
- Statement import for each bank, including password PDFs.
  I need to test these with your real statements. The files stay on your computer.

### 5. Copy your data (done 1 January 2027)
1,515 entries are in Firestore, the same number as the Sheet. Possible doubles are marked "To check", to be decided later. The Sheet has no Lending Tracker tab, so the lending list starts empty.
In the Sheet: File, Download, Microsoft Excel. In River: Settings, Copy from Old Sheet. Possible doubles are kept and marked "To check"; running it again adds only new rows.

- Copy every entry from the Sheet to Firestore. The Sheet is only read, never changed.
- Compare the number of entries and the totals for each account and month.
- The Sheet has some repeated IDs and possible double entries. Each copy gets a new ID, and I list the doubles for you to decide. Nothing is removed by itself.
- Missing months stay missing until you import those statements.

### 6. Put it online (published 1 January 2027, not yet tried on a phone)
Live at https://finance-tracker-494218.web.app. To publish a change, run `npm run deploy` in `web/`; only Hosting is published.
- Publish to Firebase Hosting. You try it on your phone and add it to the home screen.

### 7. Add bank emails (code written 1 January 2027, not set up yet)
- Code and setup steps: `web/email/`. Reads HDFC, ICICI, SBI Card and SBI savings alerts. Tested with made-up emails and pretend Google services only.
- The 7-day limit is avoided by leaving the script on its own default Google Cloud project, with no key. Still to be proved on the first real run.
- A new, separate Apps Script checks Gmail every 10 minutes.
- The Google consent screen of this project is in "Testing" mode, where sign-ins of some scripts expire after 7 days. Settle this before linking the email script to the project.
- It reads only bank alert emails, saves the entry and marks it "to check".
- The bank reference number stops doubles.
- I need to know which banks email you, and to see one sample of each.

### 8. Switch
- Use both for a short time, but add new entries only in the new app.
- Before switching, copy any entries added to the Sheet after step 5.
- The old app and the Sheet stay as a backup.

## Who does what
| You | Me |
|---|---|
| Sign in, type passwords, approve Google permission screens | Firebase setup clicks, after your yes |
| Log in to the Firebase tool once on this computer | Write and test the code |
| Choose which doubles to delete | Copy the data and check the totals |
| Test on your phone | Fix what you find |

## Downloads needed
Free packages from npm, into `web/`: React, Vite, Firebase, Motion, the PDF and Excel readers, and the Firebase command tool.
React Bits pieces are copied from their free library.

## Not tested yet
- River on a real phone.
- Your bank statements with the new import.
- Whether your banks' emails contain enough to make an entry.
- Whether the free plan limits are still the same when we set up.
