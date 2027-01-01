# New database design (Cloud Firestore)

Version 2, checked against the screens and server code of the current app. The app on branch `firebase-app` uses it.

## The layout
Everything sits under your own user folder, `users/{your id}/`, which only you can read or write.

| Collection | One record is | Fields |
|---|---|---|
| `transactions` | One money movement | `date` (`YYYY-MM-DD`), `month` (`YYYY-MM`), `type`, `amountPaise` (always positive), `accountId`, `toAccountId` (transfers), `categoryId`, `description`, `note`, `cashbackPaise`, `lendingId`, `source` (manual, import, email or sheet), `double` (possible double from the Sheet copy), `bankRef`, `toCheck`, `createdAt`, `updatedAt`, `deleted`, `oldId` |
| `accounts` | One bank, card, wallet or cash | `name`, `short`, `order`, `kind`, `bank`, `openingPaise`, `openingDate`, `active`, and for cards `limitPaise`, `statementDay`, `dueDay`, `rewardPoints`, `last4` (matches bank emails to the card) |
| `categories` | One category | `name`, `type`, `icon`, `order`, `active`, `keywords` |
| `lending` | One amount lent | `person`, `amountPaise`, `date`, `dueDate`, `note`, `closed`, `txId` (the Lend entry), `earlierPaise` (returned before the copy, with no entry) |
| `settings` | App settings | `monthlyBudgetPaise`, `alertPercent`, `keywordsVersion` (which built-in keywords the categories already have) |

Changed records carry a new `updatedAt`, set by the server. Settings is one record, `settings/app`.

## Types and what they do
| Type | Account | In budget spending |
|---|---|---|
| Expense | minus | yes |
| Investment | minus | no |
| Lend | minus | no |
| Transfer | minus from one, plus to the other | no |
| Income | plus | no |
| Cashback | plus | no |
| Recover (refund or returned loan) | plus | no |

## What each screen gets
| Screen | Shows | Worked out from |
|---|---|---|
| Home | Spent, budget left, alert | Expense entries this month, `settings` |
| Home | Income, cashback, invested, savings | This month's entries by `type`, using the counting rules below |
| Home | Money lent and not returned | `lending` minus its Recover entries |
| Home | Top categories, trend | Entries by `categoryId` and `month` |
| History | Month, year or all; type and account filters; search; totals | Filtered on the phone |
| Add | Category list for the type | `categories` by `type` |
| Add | Lend: person and due date | Makes a `lending` record and links the entry |
| Add | Recover: pick an open loan | Sets `lendingId` on the entry |
| Charts | By category and account for a month, year or period | Expense entries |
| Charts | Investment trend | Investment entries by month and category |
| Monthly summary | Months against accounts, entry count, last entry | All entries of the year |
| Settings | Budget, accounts, lending list with Pending, Partial or Paid | `settings`, `accounts`, `lending` |
| Import | Bank statements, with auto category | `categories.keywords`; longest matching keyword wins |

## Rules that keep numbers right
- **Totals are calculated**, not stored, so they cannot drift.
- **Loan status is calculated** from its Recover entries, so part payments work.
- **Money is whole paise**, so there are no rounding errors.
- **Names are stored once.** Entries point to accounts and categories by ID.
- **Balances** start from `openingPaise` on `openingDate` and count entries after that day.

## No double entries
- An entry with a bank reference gets an ID made from the account, reference, date and amount.
- Before saving an import or an email entry, the app also looks for the same account, amount and date, and asks you.
- Money moved between your own accounts shows up in two statements. The import offers to join them into one Transfer, so it is not counted as income.

## Speed and free limits
- The phone keeps its own copy, so the app opens with your data at once.
- After the first load it asks only for entries changed since last time (`updatedAt`). Accounts, categories and loans are few, so they are read whole.
- Delete sets `deleted` instead of removing the record, so other devices learn about it and Undo is easy.

## When copying from the Sheet
- "Amazon Pay" and "Amazon Pay Wallet" are one account.
- Old transfers have no destination account. They are copied as they are.
- Old loans are linked to their returns where the Sheet has the link.
- Balances need you to type an opening amount for each account.

## Backups
The free plan has no automatic database backup.
The app will have an **Export my data** button that saves a file to your device.

## Counting rules (same as the current app)
Kept as they are today, because you have reviewed them. They live in the app code, not in the database, so they can change later without moving any data.

| Screen | Money in | Also |
|---|---|---|
| Home | Income | Cashback shown on its own. Savings = income minus spent |
| History totals | Income and Cashback | Money out = Expense |
| Monthly summary | Income, Cashback and Recover | Money out = Expense, Investment and Lend |
