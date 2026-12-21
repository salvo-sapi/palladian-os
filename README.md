# PALLADIAN OS

The PALLADIAN app: a Google Apps Script web app on top of the "PALLADIAN OS" Google Sheet.

- `app/Index.html` is the app's screens.
- `app/server.js` reads and writes the Sheet.
- `setup/Code.gs` is the starter script that lives in Apps Script. It loads the two files above from this repository, so changes here go live without copy-paste or redeploying.

## One-time setup (on a computer, about 5 minutes)

1. Open the Sheet, then **Extensions → Apps Script**.
2. Replace everything in **Code.gs** with the contents of `setup/Code.gs`.
3. Delete the **Index** file in the editor (⋮ next to it → Delete). It now comes from GitHub.
4. **Only if this repository is private:** create a token on GitHub (Settings → Developer settings → Fine-grained tokens → Generate). Give it access to *salvo-sapi/palladian-os* only, with **Contents: Read-only**. Then in Apps Script go to **Project Settings ⚙ → Script Properties → Add**, with name `GITHUB_TOKEN` and the token as the value.
5. **Deploy → Manage deployments → ✎ → New version → Deploy.** Google asks for permission once more, because the script now connects to GitHub. Allow it.

The app keeps the same address.

## Updates

New versions are pushed to the `main` branch. The app checks GitHub every 5 minutes. To see a change immediately, open the app with `?refresh=1` at the end of its address.

If GitHub can't be reached, the app keeps running on the last version it loaded (for up to 6 hours).
