# Longship: build steps

Picked on 2 Jan 2027: B (oil painting) and C (on deck at night), mixed.
**Night is at home, day is the voyage.** C is for everything on the ship: Home, Add, the hold, the wood. B is for everything seen from outside: sign in, loading, the strip on top of each page, the fog and storm messages. A is not used.
To see any screen, open `home.html` or `screens.html?p=history` in a browser. Add `&size=computer`, or `&mode=over` (Home only). Names: signin, waiting, add, lend, saved, history, rows, charts, charts2, cards, cardform, import, check, categories, catform, summary, settings, lending, copy, moments, more.
All sheets are in `pictures/screens/`. Nothing is built in the app yet.

## Rules
- Only new folders: `web/src/themes/longship/` and `web/public/themes/longship/`. If another file must change, stop and ask.
- Everything is our own. Nothing from any show: no people, names, symbols, logos, title lettering, quotes or music. The carvings are our own (fern curl, two-cord plait, islands). No real religious signs, no runes, no horned helmets.
- Three surfaces only. **Sailcloth** to read and fill in, **iron plates** for names and big numbers, **wood** for the route and the oaths.
- Money is always on a solid colour, in Bitter (own ₹, even-width digits). Other text is Zilla Slab. Never use the CSS `font:` short form without setting the even digits again after it.
- Contrast at least 4.5:1. Lowest measured: 5.4 (white on the orange buttons). Smallest text: 14px.
- The bottom menu stays as it is in the app. Every button, field and number stays.
- No commit and no publishing until asked.

## Pictures
None are needed from the user. `scene/draw.sh` makes all of them again (about one hour; needs the old `B-phone-over.jpg`). Save as WebP in `web/public/themes/longship/`. Sizes below are measured at quality 78.

| Picture | Size | KB each | Where |
|---|---|---|---|
| Deck with 0 to 10 full barrels, phone | 780 × 1492 | about 70 | Home |
| The same, computer | 2160 × 1600 | about 160 | Home |
| Treasure, 5 steps, phone and computer (small piece laid on the deck) | 200 × 124 and 330 × 200 | not made yet, should be under 20 | Home |
| Deck in the storm, phone and computer | as the deck | 70 and 236: save the computer one at quality 65 so it is under 200 | Home, over budget |
| Chest with falling coins; the same chest at rest | 780 × 960 | 60 | Saved; Add |
| The same chest for the computer | 2160 wide | to draw | Saved on the computer |
| The hold, chest 1, 2 or 3 open | 1000 × 700 | 46 | Credit cards |
| Route map, phone and computer | 780 × 440, 2160 × 440 | 20 and 45 | Top of History |
| Route that repeats downwards; plain planks; small island; home harbour | 1200 wide and less | 5 to 18 | History, all backgrounds |
| Oath tablet, whole and split | 700 × 380, clear background | 20 and 28 | Money lent |
| White sail, its mask, its yard | 680 × 529 | 6, 3, 18 | Charts |
| Gold heaps, 5 in one picture | 100 × 500 | 9 | Charts |
| Ship on the sea at dawn, phone and computer strips | 780 × 256, 2160 × 300 | 14 and 34 | Top of the other pages |
| Dawn with the sail up, and with no sail | 780 × 1688, 1920 × 1200 | 100 to 166 | Sign in, loading |
| Letter | 720 × 500 | 20 | Import |
| Barrel | 256 × 380 | 7 | Monthly budget |
| Six small things | 252 × 192 | 5 | Categories |
| Five message pictures, and `preview` 400 × 180 | about 400 × 530 | 6 to 25 | Messages, Settings |

### Ten steps of food and the treasure from few downloads
- The barrels are real things in one drawing. `LIT=0` to `LIT=10` gives 11 pictures with the same camera. The app picks one: food left, rounded to 10%. **Only that one loads.** When an entry changes the step, the next one loads first and then fades in over the old one.
- The treasure is a separate small piece (`GOLD=0, .25, .5, .75, 1`) laid over the chest with soft edges. So 11 foods and 5 treasures need 16 pictures, not 55. Tested: outside that piece, the emptiest and the fullest deck are the same to the eye (average difference 0.07 of 255). See `pictures/screens/9-food-and-treasure-steps.jpg`.
- Treasure step = money saved this month ÷ money that came in: nothing, up to a quarter, half, three quarters, more.
- Home loads one deck and one treasure: about 90 KB on a phone.

## Steps
1. **Theme files.** Copy `_template`. `theme.js` (id `longship`, name Longship, fonts Zilla Slab and Bitter), `colours.css`, words: sign in "Your money, / safe in the hold"; loading "Raising the sail…"; chart "Where it / went"; invested "Gold in the chests"; next card "Tap a chest to open it".
2. **Pictures.** Run `draw.sh`, then the 11 foods and 5 treasures for phone and computer, then the wide chest. Check each file is under 200 KB.
3. **Home.** Deck, number plate on top (the northern lights stay open below it), one plate under each of the four chests, "Saved" on the treasure. Computer: latest entries on a second plate, money in on the first. Then the cards below. Over budget: the storm.
4. **Add.** Open chest on top with the amount on iron, the form on sailcloth. Edit: the same, with "To check" and Hold to delete. When saved: coins fall, then the app's own message with Undo.
5. **History.** The carved map on top; the route goes on down the left side. `DaySign` is an island with the day's name, `Entry` a dark planed panel, `HistoryEnd` the home harbour. The route tile is 280px high and repeats without a seam.
6. **Charts.** `SpendingChart`: one sail, a stripe for each kind, as wide as its share. The app colours the stripes; the white sail picture is multiplied on top for folds and light. `AccountBar`: an oar. `Plant`: a chest with five levels of gold. The month line is the app's own, coloured with CSS.
7. **Credit cards.** `CardRack`: the hold with three chests; the chosen one is open. With more than three cards, show three at a time with a "next" arrow. With one or two, cover the spare chests with a name plate that says "Empty".
8. **Import.** The letter; while a file is held over it, it glows a little. **Categories.** Match the small things by the category's name; any other category gets the sack-and-barrel picture.
9. **Monthly summary.** The table on sailcloth, first column fixed when it slides sideways.
10. **Settings.** `BudgetGauge`: a barrel with a mark you can drag. `AccountLevel`: an oar. `LoanMark` draws the whole tablet behind its row (CSS `:has`), so no shared file changes. Pending, Partial or Paid stays as text.
11. **Sign in, loading, messages, preview.**
12. **Movement** (below).
13. **Checks.** All tests; contrast; small phone, phone, tablet, computer; no accounts, more than three cards, long names, big amounts like ₹12,34,567, no entries; offline; speed on a slowed-down phone. The other themes must look the same as before.
14. Show it locally. Publish only when asked.

## What moves
| Moment | Movement | How often |
|---|---|---|
| App opens | The two torches and the fire light up (about 1 s) | Once each time the app opens |
| Home stays open | The fire breathes and the northern lights drift, very slowly | Slow; stops when the screen is hidden |
| Entry saved | The lid is open, coins drop in, gold light (about 1.1 s) | Once |
| Money spent | The deck fades to the next step: one barrel is empty | Once |
| Money saved | The gold rises one step | Once |
| History opens | The orange route is drawn downwards to today's entries | Once |
| Charts opens | The sail comes down from its yard | Once |
| Another card tapped | That chest opens, the other closes (fade) | Once per tap |
| Loan returned | The tablet splits | Once |
| Over budget | The storm fades in. Then slow rain. The lightning is still: it never flashes | Rain only; stops when the screen is hidden |

With **"reduce motion"** on, all of it stops: torches already lit, no rain moving, route and sail already there, coins already in the chest, tablets already whole or split, pictures change at once without a fade.

## What shows what
| App part | In this theme |
|---|---|
| Full barrel | 10% of the budget left. An eaten one lies on its side |
| Treasure chest | Money saved this month, in five steps |
| Four chests on deck | The three biggest accounts and "Other accounts" |
| Chest in the hold | One credit card; the chosen one is open |
| Island | One day. The harbour is the start of the month |
| Stripe in the sail | One kind of spending, as wide as its share |
| Oar | How much was spent, next to the biggest |
| Tablet | One loan. Whole: still owed. Split: paid |
| Storm | Over budget |
