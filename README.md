# PeopleSearch.im for Google Sheets and Excel

The spreadsheet add-ons of [PeopleSearch.im](https://peoplesearch.im): work emails and LinkedIn profiles for the people in a sheet, and new people from a plain description. One panel, two spreadsheet apps.

- [Excel](https://peoplesearch.im/excel): works today in Excel on the web from its file, with the steps on that page.
- [Google Sheets](https://peoplesearch.im/google-sheets)

## What is where

- `src/panel.html`, `panel.css`, `panel.js`, `core.js`: the panel. It asks PeopleSearch.im from the user's browser.
- `src/host-google.js` with `src/Code.gs`: the spreadsheet as Google Sheets has it.
- `src/host-excel.js`, `src/excel-manifest.xml`, `src/excel-connected.html`: the spreadsheet as Excel has it, its manifest, and where a sign-in returns to.
- `build.mjs`: writes `dist/` (the Apps Script project) and the pages Excel opens from peoplesearch.im.
- `test/`: `node --test test/core.test.mjs` for the logic, `node test/panel.mjs` for the whole panel in both apps over a spreadsheet in memory.

## How it behaves

The panel can read and write the file it is opened in, and no other. In Google Sheets it asks for two permissions: that spreadsheet, and the side panel. No Gmail, no Drive.

A row that has its answer is never looked up or charged again, so a stopped run continues by reading the sheet. Answers follow their row when the sheet is sorted during a run. A person who is not found costs nothing.
