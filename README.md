# PeopleSearch.im for Google Sheets

The Google Sheets add-on of [PeopleSearch.im](https://peoplesearch.im): work emails and LinkedIn profiles for the people in a sheet, and new people from a plain description.

- `src/Code.gs`: reads and writes the open spreadsheet, and keeps the user's own connection.
- `src/panel.html`, `panel.css`, `panel.js`, `core.js`, `host-google.js`: the side panel. It asks PeopleSearch.im from the user's browser.
- `build.mjs`: puts them together in `dist/`, which is what the Apps Script project holds.
- `test/`: `node --test test/core.test.mjs` for the logic, `node test/panel.mjs` for the whole panel over a spreadsheet in memory.

Two permissions: the spreadsheet it is opened in, and the side panel. No other file, no Gmail, no Drive.

A row that has its answer is never looked up or charged again, so a stopped run continues by reading the sheet. Answers follow their row when the sheet is sorted during a run. A person who is not found costs nothing.
