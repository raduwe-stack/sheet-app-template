# Sheet App Template (Version 1.1.1)

**Turn a Google Sheet into a polished app for your small business. No server, no monthly fee, no coding.**

Open one link on your phone or laptop and start working. Your data stays in your own Google Drive. When your needs change, you edit a simple table in the spreadsheet, and the app follows.

The first ready-made package is **Library**: books, members, loans, due dates and fines.

## What you get

- **A real app feel**: phone and laptop layouts, light and dark mode, three color themes
- **A library cat** that wakes up, leaps into the app, and tells you when a loan is late
- **A living bookshelf** on the home page: late books stick out, and in full effects every book turns in 3D
- **Swipe to return** a loan, with Undo
- **Your own fields, without code**: add tables and fields in the spreadsheet, tap *Apply changes*, done
- **Safe access without passwords**: the first device becomes the master and approves, limits or blocks the others
- **History**: every change, with the time and the device
- **PDF reports**: monthly and yearly, A4, with your business name and optional logo
- **Yearly archive**: a full copy is saved first, then finished records are cleared so the app stays quick
- **Daily backup** (optional): the last 14 copies are kept
- **Sample data**: look around before you enter anything, then remove it with one tap

### Library package

- Books with several copies, members, and loans of up to three books at once (you choose the limit)
- Due dates and late fines are worked out for you. A fine is fixed on the day the book comes back
- Borrowed, Returned and Overdue are always up to date
- Reports: most borrowed books, late returns, most active members, fines

## Install

You need one Google account and a computer. Follow **[GUIDE.md](GUIDE.md)** step by step.

## How it works

1. You paste the files from `apps-script/` into a new Apps Script project in your own Google account.
2. You run `setup()` once. It creates a new spreadsheet in your Google Drive.
3. You deploy the project as a web app and get one link. That link is your app.

The code contains no IDs, tokens or secrets, and nothing is sent to the author.

## Files in `apps-script/`

| File | What it holds |
|---|---|
| `Config.js` | The few values you may change, `setup()`, and the web page |
| `Core.js` | Tables, fields, records, settings and history. The same for every package |
| `Access.js` | Device registration and permissions |
| `LoanFlow.js` | The Loan-Return rules, reusable for other packages such as tool rental |
| `Package_Library.js` | The Library package: starting tables, fields and sample data |
| `Reports.js` | PDF reports, yearly archive, daily backup |
| `Text.js` | Every text in the app, ready to translate |
| `Index.html` | The app page |
| `appsscript.json` | Project settings |

## Good to know

- The app needs an internet connection.
- Google may show a small notice above the page. It comes from Google and cannot be removed by the code.
- "Anyone with the link" can open the page, but new devices see nothing until you approve them, unless you choose *View only* in Settings.

## For developers

`node tests/run.js` tests the rules on simulated Google services. `node tests/preview.js` builds `tests/preview.html`, the whole app in one browser page for trying out changes. After adding a text, run `node tests/build-text.js`.

## License

[MIT](LICENSE). Made by raduwe.
