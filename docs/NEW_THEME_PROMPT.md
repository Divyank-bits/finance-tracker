# Prompt: make a new theme

For anyone who wants a new look in the River app. Copy the prompt below into Claude Code (opened in this project), fill in the top part, and send it. Everything after the prompt is background that Claude should read, and you can too.

How themes work, file by file: [web/src/themes/README.md](../web/src/themes/README.md). Themes already built or planned: [HISTORY.md](HISTORY.md), section 4.

## The prompt

Replace everything in `[square brackets]`. If you do not know something, delete the line and Claude will suggest it.

```text
Add a new theme to this app.

MY THEME
- Name: [e.g. Night Train]
- Id (small letters with dashes): [night-train]
- The place and the mood: [e.g. An old sleeper train crossing mountains at night. Warm lamps, cold windows, quiet.]
- What shows the budget left: [e.g. the coal in the engine / lit windows, ten of them]
- Home: [what I want to see first]
- Add: [what happens when an entry is saved, about one second]
- History: [e.g. stations along a line]
- Charts: [e.g. ...]
- Credit cards: [e.g. ...]
- Money lent: [e.g. luggage tags]
- Over budget: [e.g. the lamps turn red and snow falls]
- Colours: [four to six colours in words]
- I do NOT want: [...]
- My own pictures, if any: [file names, and that I have the right to use them]

READ FIRST
docs/HISTORY.md, docs/NEW_THEME_PROMPT.md, web/src/themes/README.md, then the themes vault-job and smoke-brass as examples. Start from web/src/themes/_template.

WORK IN THESE STEPS. STOP AND WAIT FOR ME AFTER 1, 2 AND 3.
1. Show me three very different Home designs, each as a phone picture and a computer picture, with the same made-up numbers. Say in one line what each one is. I will pick one, or a mix.
2. In the picked style, show me every other screen: Home over budget, Add, the moment after saving, History, Charts, Credit cards, Import, Categories, Monthly summary, Settings with money lent, Sign in, Loading. Write a PLAN.md with the build steps. Keep designs in web/design/<id>/.
3. When I say yes, build it on this computer only, test it, and show me pictures from the real app.
4. Commit or publish only when I say so.

RULES
- Only new folders: web/src/themes/<id>/ and web/public/themes/<id>/ (and web/design/<id>/ while designing). If any other file must change, stop and tell me why.
- A theme changes looks only. Every button, number and field stays and works the same.
- Everything must be original. Nothing from any film, show, game or brand: no characters, actors, place or family names, symbols, logos, title lettering, quotes or music. A mood is fine, a copy is not. No real religious symbols as decoration.
- Bold, cinematic and hand made. It must not look like a typical AI design or a standard dashboard.
- Draw the pictures in code. Where a real picture would look better, ask me first, in one table: what, where, size, why. Never download or generate one yourself.
- Money is always on a solid panel, never straight on a picture. Text contrast at least 4.5:1. Smallest text about 14px. Digits of equal width and a proper ₹.
- A few big moments, calm everywhere else. No fast flashing. All motion stops when "reduce motion" is on.
- Smooth on an average phone. Each picture under 200 KB, and load only the ones the open screen needs.
- Follow the checklist in docs/NEW_THEME_PROMPT.md before you say it is done, and tell me honestly what you could not check.
- When it is done, update docs/HISTORY.md.

Use short, simple English and show me pictures instead of long text.
```

## A filled-in example

This is the kind of brief that worked well. It became the Smoke & Brass theme.

> A 1920s industrial city and a betting shop: brick, fog, furnace glow, brass, chalk. Home: a big chalk board showing money left, with brass gauges. Add: chalk writes the spend, then a brass stamp. History: a bookmaker's ledger. Accounts: iron safes. Money lent: IOU slips on a spike. Over budget: the furnace flares red. Colours: coal black, brass, brick red, fog grey, cream.

Why it works: one place, one clear object for each screen, one idea for the budget, and the colours in words.

## The design we have followed so far

- **One world, not a skin.** Each screen is a different corner of the same place. Changing only the colours is not enough.
- **The budget is a thing you can see.** Gold bars in a vault, ten street lamps, food barrels, glass around a clock. Ten steps are easy to read: one step is 10%.
- **Over budget changes the whole scene** and is clear in one look. It also says "Over budget" in words.
- **The place is the star.** No big character in the middle of the screen.
- **Three designs must really differ** in drawing style, not only in colour. The owner often picks a mix.
- **Same menu, same places.** Home, History, +, Charts, Settings stay where they are.
- **The number comes first.** "Left to spend" is the biggest thing on Home.
- **Words fit the world but stay plain:** "Lighting the lamps…", "Your money, in good hands." Buttons keep their normal names.
- **Real materials.** Wood grain, worn ink, soft light. Avoid glass cards, purple gradients, glowing blobs and rows of equal rounded boxes.
- **Fonts:** one with character for headings and amounts, one easy font for text. Check that the amount font has its own ₹.

## Good to know when building

Found while building the other themes.

**Layout**
- A phone is always 390 wide and is scaled to fit. On a computer the page is about 610 to 1700 wide, and the side menu is 210 or 88. `useContext(Stage)` gives `wide`, `width`, `height` and `mainWidth`.
- On a phone `.columns` and `.col` are `display: contents`. Set them to `block` if a page needs one shared background, as in a ledger.
- Shared parts such as "Top categories" and "Latest entries" arrive ready-made. Restyle them with CSS.
- Some shared parts set sizes inline, so the theme's CSS may need `!important`.

**CSS**
- Every rule starts with `[data-theme='<id>']`. Every `@keyframes` name starts with the id.
- "Reduce motion" turns off all animations and transitions, so `onAnimationEnd` never fires. Do not wait for it: check for reduced motion and go on at once.
- A wooden or metal frame that must fit any size: one picture used with `border-image`, cut in nine.
- Only slow things may repeat (a glow over about 4 seconds, rain, water), and only with `opacity` or `transform`.

**Pictures**
- Names are listed in `theme.js`. WebP, twice the shown size, under 200 KB. Write any text with the app, never inside a picture.
- For a scene with steps (0 to 10), make one picture per step and load only the one needed.
- Keep moving pieces (needle, hand, stamp) as separate pictures with a clear background.
- Five small moment pictures, about 400 × 530 with a clear background: `entry-saved`, `nothing-found`, `statement-read`, `loan-returned`, `over-budget`. And `preview`, about 800 × 360, for Settings.
- Dark pictures show square blocks when pressed too hard. Use a higher quality for those.

## Checklist before saying "done"

- [ ] `npm test` and `npm run build` pass in `web/`.
- [ ] `git status` shows only the theme's own new folders.
- [ ] Looked at every screen in the real app (`http://localhost:5173/?demo`): phone 390 × 844, small phone 360 × 640, tablet, computer.
- [ ] Over budget, no entries at all (`?demo=empty`), long account names, amounts like ₹1,23,45,678, one card and more than three cards.
- [ ] Text contrast measured, at least 4.5:1, over pictures too (`web/design/tools/shots.mjs`, page `"home@@contrast"`).
- [ ] With "reduce motion" on, nothing moves and nothing is missing.
- [ ] Every picture under 200 KB. The app still works if a picture is missing.
- [ ] Smooth on a slowed-down phone (`SLOW=4` with the same tool).
- [ ] The other themes look the same as before.
- [ ] `docs/HISTORY.md` updated.
