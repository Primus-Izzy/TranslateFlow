# TranslateFlow

**Translate cells in Google Sheets with Google Translate: into new columns, a new sheet or in place, without touching formulas, numbers or dates.**

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)
Repository: <https://github.com/Primus-Izzy/TranslateFlow> · Website: <https://primus-izzy.github.io/TranslateFlow/>

## Features

- **Translate a selection** into any of 133 languages, from a language you choose or with Google's automatic language detection.
- **Three places for the translations**:
  - *new columns*: columns are inserted right of the selection, so existing data moves over instead of being overwritten; each new column gets a note saying which column and language it holds;
  - *a new sheet* such as "Products (ES)", with the translations at the same cell addresses (an existing sheet is never replaced);
  - *in place*, after a warning, replacing the original text.
- **Only text is translated**: formulas, numbers, dates, TRUE/FALSE, email addresses, links and codes without letters are left alone (and copied unchanged to new columns or sheets). In a new sheet, formulas are copied as formulas, so they work on the translated cells.
- **Formatting and column widths** can be copied to new columns and sheets.
- **Large selections** are translated in batches with a real progress bar and a Stop button; finished cells are written as it goes, so nothing is lost when you stop or when Google's daily limit is reached.
- **Glossary**: brand and product names (up to 200 terms) that must never be translated; they come back exactly as written in the cell.
- **Translation memory**: every translation is remembered per language pair, so the same text is not sent to Google again (and repeated texts in one range are translated once). When Google asks to slow down, TranslateFlow waits and continues.
- **Detect language** of the selected cells with Google Sheets' `DETECTLANGUAGE` function (up to 200 cells), from the sidebar or the menu.
- **Text tab** to translate text you type or paste, without changing the sheet.
- **Quick Translate** from the menu: type a language name or code and the selection is translated.
- **`=TRANSLATE_SHEET(text_or_range, target, [source])`** formula for cells and ranges.
- **History** of translations (time, languages, number of cells and characters, where) in a hidden sheet, and **Settings** for default languages, where translations go, formatting and history.
- **Swap languages** buttons, the languages you used last are remembered, and a **Help** dialog.

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. In **Project Settings** (gear icon), tick **Show "appsscript.json" manifest file in editor**.
4. For every file in [`src/`](src/), create a file with the same name in the editor and paste its contents:
   - script files (**+ > Script**, enter the name without `.gs`): `Code`, `Translate`, `Languages`;
   - HTML files (**+ > HTML**, enter the name without `.html`): `Sidebar`, `Settings`, `Help`;
   - `appsscript.json`: replace the existing content.
5. Save, then reload the spreadsheet. The menu appears under **Extensions** (as **TranslateFlow** once installed as an add-on; a script added this way may show it under the project's name).
6. The first time you use a menu item, Google asks you to authorize the script.

**(b) With [clasp](https://github.com/google/clasp)** (Node.js 20 or later)

1. Turn on the Apps Script API at <https://script.google.com/home/usersettings>.
2. In this folder run:
   ```bash
   npm install
   npm run deploy -- login
   npm run deploy -- setup
   npm run deploy -- push
   ```
3. Open the project (`npm run deploy -- open`, or <https://script.google.com>) and choose **Deploy > Test deployments > Install**, then open a spreadsheet and use **Extensions > TranslateFlow**.

## Usage

1. Select the cells to translate and choose **Extensions > TranslateFlow > Open TranslateFlow**. The sidebar shows how many of the selected cells hold text. If you select other cells, click **Refresh** (or click into the sidebar).
2. Pick **From** (or *Auto-detect*) and **To**, and where the translations go: **new columns**, **a new sheet** or **in place**. Tick **Copy cell formatting and column widths** to keep the look of the original cells.
3. Click **Translate selection**. Large selections (up to 2,000 cells with text per run) show a progress bar; **Stop** keeps what is already translated. For *in place*, confirm the warning first.
4. **Detect language** (in the sidebar, or **Extensions > TranslateFlow > Detect Language of Selection**) lists the languages of the selected cells.
5. The **Text Mode** tab translates text you type; the result can be copied from the box. In the **Glossary** tab, add the terms that must stay unchanged (for example your brand name) and switch the glossary and the translation memory on or off; **Clear Memory** forgets remembered translations.
6. **Quick Translate Selection** (menu) asks for a language (for example `Spanish` or `es`) and translates the selection with the output option from Settings.
7. In a cell, `=TRANSLATE_SHEET(A2, "es")` or `=TRANSLATE_SHEET(A2:A20, "fr", "en")` returns translations as a formula.
8. The **History** tab lists recent translations; **Open history sheet** shows the full list and **Clear history** empties it. **Extensions > TranslateFlow > Settings** sets the default languages, where translations go, formatting and history for the spreadsheet.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/script.container.ui` | Show the TranslateFlow menu, sidebar, dialogs and messages inside Google Sheets. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Read the selected cells and write the translations, the translated sheet and the history in the spreadsheet where you use the add-on. No other files. |

Translation uses Apps Script's built-in Google Translate service (`LanguageApp`), which needs no extra permission. TranslateFlow does not request your email address or any Drive, Gmail or external-request scope.

## Privacy

TranslateFlow works only with the spreadsheet you use it in. The text you translate is sent to Google Translate, a Google service, through Apps Script (and, for language detection, Google Sheets' `DETECTLANGUAGE` function); it is not sent anywhere else. Settings and the glossary are stored in the spreadsheet's document properties and the languages you used last in your own user properties. The history (time, languages, number of cells and characters, where the text came from and went; not the texts and not your email address) is kept in a hidden "TranslateFlow History" sheet. The translation memory keeps each translated text and its translation in a hidden "TranslateFlow Memory" sheet (up to 5,000 entries): anyone who can edit the spreadsheet can unhide it, so switch the memory off or clear it for sensitive data. The sidebar loads no third-party resources.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # renders the sidebar and dialogs in headless Chromium and clicks through them
npm run check     # readable static-check report
```

`npm run test:ui` needs Chromium for Playwright: `npx playwright install chromium`.

Layout:

- `src/` - the add-on: `Code.gs` (menu, dialogs, glossary, translation memory, settings, selection info, text translation, detection, history, the custom function), `Translate.gs` (the batch translation engine), `Languages.gs` (language list and codes), the HTML files (`Sidebar`, `Settings`, `Help`) and `appsscript.json`.
- `test/` - static, smoke and unit tests (`translateflow.test.mjs`), run against an in-memory Apps Script mock with a fake translator.
- `test-ui/` - browser tests, including selection, new columns, in place, Stop, Text, History and Settings flows (`translateflow-flows.test.mjs`).
- `tools/` - the Apps Script mock (`gas-mock`), the static checker, the browser harness and the clasp deploy helper.

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: <https://github.com/Primus-Izzy/TranslateFlow/issues>. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT - see [LICENSE](LICENSE).
