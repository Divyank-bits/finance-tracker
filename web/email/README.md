# Bank emails → River

A separate Apps Script that checks Gmail every 10 minutes and adds bank alerts as entries marked "To check".
It reads HDFC, ICICI, SBI Card and SBI savings alerts. Union Bank has sent none so far.

## Set up (once)
1. `npm run build:email` in `web/` makes `email/dist/Code.js`.
2. At script.google.com, signed in with the Google account that owns the Firebase project and gets the bank emails, make a new project.
3. Put `Code.js` in `Code.gs`. In Project Settings, show `appsscript.json` and replace it with `email/appsscript.json`.
4. Add a script property `UID`: your user ID from Firebase console → Authentication → Users.
5. Run `preview` and approve the permissions. It lists what it finds and saves nothing.
6. Run `start`.

Leave the script on its own default Google Cloud project. Linking it to the Firebase project would make the
sign-in expire every 7 days, because that project's consent screen is in "Testing".

Run `stop` to turn it off. A card is matched by its last four digits: set them in River → Credit cards.
