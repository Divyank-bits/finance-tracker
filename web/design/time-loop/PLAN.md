# Time Loop: build steps

Style picked on 2 Jan 2027: A (moon clock) and C (wheels in moss), mixed. B is not used.
- **A, moon clock:** Home, sign in, loading, the top of every page.
- **C, wheels in moss:** where you look closely: Add, Charts, Credit cards, Import, the budget in Settings.
- **One amber thread** joins the days in History.

To see any screen, open `screens.html?p=history` in a browser. Names: `home signin waiting refused add edit saved history nothing charts cards cardform import check categories summary settings lending copy moments more`. Add `&size=computer`, `&y=600` (scrolled down) or `&mode=over` (Home only). All screens together: `pictures/screens/`.
Nothing is built in the app yet.

## Needs a yes first
**Last month and next month.** The app gives a theme only this month's sums. To show last month and the guess, one small change is needed outside the theme folder: `web/src/screens/Home.jsx` must also pass the last months to the theme. `monthTrend` in `calc.js` already works them out, so it is about two lines, and the other themes do not change.
- The guess for next month = the middle one of the last three finished months. It always says "only a guess". With fewer than three finished months it says "Not enough months yet".
- If the answer is no: the two small clocks stay in the fog without numbers, and the three-month strip is left out.

## Rules
- Only new folders: `web/src/themes/time-loop/` and `web/public/themes/time-loop/`. Nothing else, apart from the change above if you say yes.
- Everything is our own. Nothing from any show: no people, names, symbols, logos, title lettering, quotes or music. No three-loop knot, no cave door, no yellow raincoat.
- Money is always on a solid dark panel or a cream plate, in Vollkorn (own ₹, even-width digits). Numbers on dials and wheels are only day numbers and list numbers.
- Text contrast at least 4.5:1. Lowest measured on the screens: 8.2 (the Pending badge). Lowest painted number on a dial: 4.6 ("30", over budget, computer).
- Smallest text 14 px.
- No commit and no publishing until asked.

## Pictures
None are needed from the user. All are drawn by our own code: `scene/build.sh WORKFOLDER OUTFOLDER` makes them again (long; add `quick` for a rough test). Each is WebP, under 200 KB, for `web/public/themes/time-loop/`.

| Picture | Where | KB |
|---|---|---|
| `home-phone`, `home-phone-lit` | Home, phone | 130, 83 |
| `home-wide`, `home-wide-lit` | Home, computer | 161, 92 |
| `home-phone-over`, `home-phone-over-lit` | Over budget, phone | 123, 89 |
| `home-wide-over`, `home-wide-over-lit` | Over budget, computer | 151, 101 |
| `gate-phone`, `gate-wide` | Sign in, loading, dim background | 145, 147 |
| `strip`, `strip-lit` | Top of every page | 36, 23 |
| `wheel`, `wheel-lit` | Add, Edit | 175, 120 |
| `saved` | Saved | 59 |
| `gauge`, `gauge-lit` | Budget in Settings | 42, 46 |
| `cards`, `cards-lit` | Credit cards | 105, 158 |
| `import` | Import | 94 |
| `floor` | Moss background | 158 |
| `hand`, `cap`, `bead`, `shroom` | Clock hand, its brass cap, entry bead, mushroom | 3, 1, 1, 11 |
| `gear-16` to `gear-46`, `gear-lamp` | Charts | 6 to 27, 30 |
| `entry-saved`, `statement-read`, `over-budget`, `nothing-found`, `loan-returned` (now named `m-…`) | Messages | 38, 46, 55, 38, 21 |
| `preview` | Settings | 11 |

Home on a phone loads about 220 KB, on a computer about 260 KB. Only the pictures of the open screen load.

## How the clock works
Every clock has four layers, so the app can move it without new pictures:
1. **Base picture.** The scene with a dark ring and no hand.
2. **Lit picture** (`-lit`). The same scene with all 70 glass panes lit; far from the clocks it is black. It lies exactly on top. Two CSS masks cut it, so only lit panes show: a round slice for the share of money left, and a ring for the panes. A softer, wider copy makes the glow on the metal.
3. **Hand.** One see-through picture. Its turning point is 76.69% from its top. CSS turns it: 12° for each day.
4. **Brass cap** over the middle.

- **Ring** = money left. Each pane is 1/70 of the budget (₹1,000 if the budget is ₹70,000). Spent panes go dark from the top, clockwise.
- **Hand** = days gone. Day 15 points straight down, day 30 up. Day 31 stays at 30.
- If the hand points at a lit pane, you spend slower than time. If it points at a dark one, you spend faster.

## Steps
1. **Theme files.** `theme.js`, `colours.css`, fonts (Vollkorn for everything, Bona Nova for dial numbers), words.
   Colours: panel #0B1314, text #EFE8D3, quiet text #B9C4BC, amber #E9AF4E, over budget #FF9C7A, money in #A7D59A, plate #ECE5D0.
   Words: "Your money, day by day." / "Winding the clock…" / "Not your clock" / "What each month held" / "Where it went" / "Month by month" / "Growing in the moss" / "Glass shows this month's spending" / "Tap a wheel to see that card".
2. **Pictures.** Copy the list above from `scene/`, take `m-` off the five message names.
3. **The clock.** One component: size, share left, day, over budget. Used on Home, page tops, sign in, loading, Add and Settings.
4. **Home.** Clock in the forest, money left, "On track" or "Running low", ring and hand in words, three months side by side, then the app's own cards below. Over budget: cold blue forest, last panes rust red, "The clock is turning back".
5. **Add and Edit.** The big wheel on top, the amount on a cream plate. Saved: the bead falls into today's place, then the app's own message with Undo.
6. **History.** The amber thread: a small clock for each day, a bead for each entry, a green bead for money in.
7. **Charts.** One wheel for each category; the area of the wheel is the amount and the teeth fit together. The numbers match the list. Bars are rows of glass panes. Investments are mushrooms. The line is the app's own chart in amber; the rope look is only added if it can be done inside the theme folder.
8. **Credit cards, Import, Categories.** Three wheels at a time; the chosen one is lit. With more than three cards the next three come in. Import: a paper strip comes out of the clock.
9. **Monthly summary.** The app's table, with the thread down the side.
10. **Settings.** Budget on the small clock (drag the hand, or type). Glass bars for accounts. Loans as rope loops.
11. **Sign in, loading, not invited, small messages.**
12. **Movement** (below).
13. **Checks.** All tests; contrast; small phone, phone, tablet, computer; more than three cards, no accounts, long names, big amounts, no entries, day 31, no budget; offline; speed on a slowed-down phone. The other themes must look the same as before.
14. Show it locally. Publish only when asked.

## What moves
| Moment | Movement | How often |
|---|---|---|
| App opens | The hand turns to today, the panes light up (about 1.2 s) | Once each time the app opens |
| Entry saved | The clock ticks once, the bead falls into its place (about 1 s) | Once |
| Money spent | The used panes go dark, one by one | Once |
| History opens | The thread draws itself from today down (about 0.8 s) | Once |
| Charts open | The wheels turn a little together and stop (about 1 s) | Once |
| Other card picked | Its wheel lights up, the old one goes dark | Once |
| Loan returned | The open loop closes and turns green | Once |
| Over budget | The hand creeps backwards, 12° in 8 s, then fades back to today. No flashing | Slow; stops when the screen is hidden |
| Rain | Very thin, slow. Home and sign in only | Slow; stops when the screen is hidden |

Only `transform` and `opacity` move, so an average phone stays smooth. The light in the ring changes only when the amount changes.

With "reduce motion" on, all of it stops: the hand is already at today, the panes already lit, the bead already in place, no rain drops moving. Over budget then shows the still grey marks of the hand and the words "The clock is turning back".

## What shows what
| App part | In this theme |
|---|---|
| Glass ring | Budget left |
| Clock hand | Days gone in this month |
| Small clock on the left, in fog | Last month |
| Pale clock on the right, half drawn by mist | Next month, only a guess |
| Bead | One entry; green is money in |
| Small clock on the thread | One day |
| Brass wheel in Charts | One category; bigger wheel, more money |
| Big wheel in Credit cards | One card; the lit one is open |
| Row of glass panes | Spending of one account or category |
| Mushroom | Money invested in one month |
| Open rope loop | A loan not paid back; closed and green is paid |
| Moss, rain, trees | Decoration only |
