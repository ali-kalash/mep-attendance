# MEP Attendance

Phone check-in page for MEP staff. The page (this repository, on GitHub Pages) talks to an Apps Script web app bound to the Google Sheet "Attendance Log Schedule".

- `index.html`, `style.css`, `app.js`, `mep-logo.png`: the page.
- `config.js`: the Apps Script web app URL.
- `apps-script/Code.gs`, `apps-script/appsscript.json`: the server code, pasted into the sheet's Apps Script editor.

Checks on every tap: personal link token, approved phone (one per employee), phone location within the office radius (set in the sheet's Config tab), and button order. Times come from the server clock (Asia/Muscat). Every tap, accepted or refused, is written to the hidden Log tab.
