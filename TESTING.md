# TranslateFlow test report

Version 1.1.0, tested 2026-12-08. This version is built on the owner's latest TranslateFlow (the August 2026 remediation: Settings dialog, delimiter batching, glossary, translation memory, honest "keyword" language guess) and adds our review of the January original on top of it.

## How it was tested

| Suite | Command | Result |
|---|---|---|
| Static checks (syntax, sidebar/server wiring, menu handlers, Apps Script API typecheck, manifest scopes, XSS heuristics) | `npm run check` | 0 errors, 0 warnings |
| Static + runtime smoke + unit tests | `npm test` | 33 tests, 33 pass, 0 fail |
| Browser tests (headless Chromium, 300 px sidebar) | `npm run test:ui` | 6 tests, 6 pass, 0 fail |
| The owner's checkers (`tools/*.js` of the owner's folder, run on the final `src/`) | see below | all clean |

- **Runtime smoke tests** (`test/smoke.test.mjs`) load the server code in the gas-mock Apps Script runtime, build the menu in `AuthMode.NONE` and `FULL`, run `onInstall`, and run every menu item on a sample spreadsheet, alone and one after another.
- **Browser test** (`test-ui/ui.test.mjs`) opens the sidebar, Settings and Help in Chromium with `google.script.run` wired to the server code, fills the forms and clicks every button.
- **Flow tests** (`test-ui/translateflow-flows.test.mjs`, 2 tests) use a product list with markup in a description, a formula, numbers and dates. The first checks the live selection (refreshed after selecting other cells, text escaped), the four tabs fitting on one row at 300 px, translation into a new column (the Price column moves right instead of being overwritten), the glossary (add with Enter, a term with an apostrophe and markup removed with its own button, the glossary term never sent to Google), the in-place warning (Cancel changes nothing, Continue translates and the formula follows), language detection, memory statistics and Clear Memory with their inline confirmation, the Text tab, and the history (open, clear). The second translates 31 long cells in chunks, clicks **Stop** during the progress bar (the translated cells stay), and saves Settings (same source and target rejected, the glossary switch untouched). The Stop test holds the second chunk back until Stop has been clicked, so it no longer races the server (Playwright's commands and the mock server share one Node process; without the gate the test failed on a slow machine). Both tests were run several times in a row without a failure.
- **Unit tests** (`test/translateflow.test.mjs`, 19 tests, with a fake translator in place of Google Translate) cover:
  - the menu in `AuthMode.NONE`, handlers, `onInstall`, the sidebar and dialogs; opening the add-on creates no sheet;
  - sidebar data as plain data (counts of text, formula and other cells, whole-column selections trimmed to the data, 133 languages with no Auto-detect target, glossary and memory statistics);
  - new columns inserted next to the selection, only words translated in one batched call, numbers/dates/formula values copied, the formula untouched, formats, widths and notes copied;
  - in place: formulas, numbers, dates, booleans, emails, links and codes unchanged; translations that look like a formula, a percentage or a number are stored as text;
  - a batch whose `@@@` delimiters come back mangled is translated cell by cell and every cell stays aligned;
  - new sheet: an existing sheet with the same name is never touched, same cell addresses, formulas copied as formulas, frozen rows;
  - chunked translation with a simulated clock: progress after each chunk, finished cells written each time, one history row per job, tampered or stopped jobs rejected; more than 2,000 cells with text refused up front;
  - Google's limits: a rate limit retried after a back-off, a persistent rate limit paused and continued, the daily quota stopping cleanly with finished cells kept, other failed cells left as they were;
  - long texts split into pieces of at most 4,500 characters, leading/trailing spaces kept, HTML entities decoded;
  - the glossary: terms never sent to Google, restored exactly as written in the cell (capitalisation kept), texts that already look like a marker translated without protection and reported, the 200-term / 9,000-character limits;
  - the translation memory: no Google call for a remembered text, a text holding glossary terms always translated fresh, remembered text written as text (never a formula), the user's own sheet with the same name never written to;
  - validation messages (no text, same languages, unknown language or output, empty cells, TranslateFlow's own sheets) with nothing changed;
  - Quick Translate (prompt text, language names, unknown languages, Cancel, the output setting, the last language as default);
  - language detection through a temporary sheet that is removed again (quoted sheet names, 200-cell sample, active sheet restored);
  - the Text tab (Google detects the language, glossary applied, friendly messages for the daily limit and for "busy");
  - settings: a fresh spreadsheet defaults to history on and formatting on, values are validated, saving one part (Settings dialog or glossary switch) never resets another;
  - history newest first with times in the spreadsheet time zone, hidden sheet, open and clear, and a user's own sheet named "TranslateFlow History" never written to;
  - the `TRANSLATE_SHEET` formula on cells and ranges, non-text passthrough, language validation.
- Screenshots of the sidebar were reviewed at the 300 px sidebar width.

### The owner's checkers

Run on the final `src/` laid out as `<root>/TranslateFlow/` (`tools/` of the owner's folder, root argument): `addon`, `wiring`, `smoke`, `ux`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`, `run` (menu, setup, second setup), `idtest`, `crud`, `formula`, `injection`, `undo`, `finance`, `logic`, `tz`, `locale`, `silent`, `stub`, `dead`, `blast`, `preview`. Every one reports 0 findings (`idtest`, `undo`, `finance`, `logic`, `locale` and `preview` find nothing applicable in this add-on: it has no ID generator, undo function or money arithmetic). On the owner's own version the only findings were `dead`: `batchTranslate` (never called; removed here).

Where the owner's checkers and ours differ: none changed a result. The owner's `scopes` accepts `userinfo.email` for `Session.getActiveUser().getEmail()`; the new history does not need an email address at all, so the scope was removed rather than justified.

## What the owner's version had already fixed

Of the 26 bugs in our review of the January original, the owner's version had fixed 2 completely and 3 partly; 21 were still present.

| Our bug | State in the owner's version | Decision |
|---|---|---|
| 1 Settings dialog missing | Fixed: `Settings.html` written, `getSettings`/`saveSettings` | Kept their dialog and styling; removed the Batch Size field (see Removed) |
| 22 unescaped sidebar output | Fixed: `escapeHtml` applied everywhere, including `sampleText` | Kept |
| 5 source language guessed from stopwords | Partly: `translateRange` passes `''` so Google detects (kept), but the Text tab (`Code.gs:806-833`) still guessed and skipped "a cat" → Portuguese | Text tab fixed too |
| 6 fake detection confidence | Partly: relabelled "Guess Language (keyword check)", no percentage, but still a six-language word list | Replaced by real detection (`DETECTLANGUAGE`) |
| 11 per-cell calls, 6-minute limit | Partly: delimiter batching with fallback and a 2,000-cell cap (kept), but all cells written once at the end, no retry on rate limits, no splitting of long texts, repeated texts translated again | Chunked jobs, progress, Stop, back-off, splitting; their batching and cap kept |

## Bugs still present in the owner's version, fixed here

Line numbers refer to the owner's files (`/home/user/gsheet/TranslateFlow/`). Everything marked "reproduced" was confirmed by running the owner's `Code.gs` in the mock runtime.

| # | Where (owner's version) | Symptom | Fix |
|---|---|---|---|
| 2 | `Code.gs:732-751` | "New Column" wrote into the columns right of the selection, overwriting their data (reproduced: Price and Added replaced), then overwrote the translated header row with "Translated (ES)" labels. | Columns are inserted; each new column gets a note naming its source column and language. |
| 3 | `Code.gs:753-765` | "New Sheet" called `clear()` on an existing sheet named like "Products_ES" (reproduced: the user's notes were wiped), and placed results at A1. | A new sheet with a free name ("Products (ES)", "Products (ES) 2"), same cell addresses. |
| 4 | `Code.gs:594, 701-706, 730` | Every cell was converted with `toString()`: numbers became text, dates became "Mon Jan 15 2024 05:00:00 GMT…", booleans were translated, formulas replaced by their value (reproduced in in-place mode: `=A3&" set"` became "Pen set"), codes sent to Google. | Only cells with words are translated; formulas, numbers, dates, booleans, emails, links and codes are never changed; translated text that Sheets would re-interpret is written as text. |
| 5 | `Code.gs:806-833` | The Text tab guessed the language from stopwords: "a cat" → Portuguese came back untranslated (reproduced). | Auto-detect lets Google detect. |
| 6 | `Code.gs:857-962` | Language "guess" recognised six languages by word list and reported everything else as "Not recognized". | Real detection with Google Sheets' `DETECTLANGUAGE` on up to 200 cells, shown in the sidebar and the menu. |
| 7 | `Code.gs:1316-1352` | `getSettingValue` fell back to a hidden settings sheet; `getOrCreateSheet` created visible, header-less "TranslateFlow Settings", "Translation History" and "TranslateFlow Memory" sheets during a translation and switched to them (reproduced: the active sheet was "Translation History" afterwards). | Document properties are the only settings store; TranslateFlow's sheets are created hidden on first use and the user's sheet stays active. |
| 8 | `Code.gs:42-94` | "Initialize TranslateFlow" had to be run first or the history had no header. | Removed: nothing needs initializing. |
| 9 | `Code.gs:1153-1182` | `getTranslationHistory` returned `Date` objects (the sidebar received `null`), treated the first history row as the header (reproduced: with no Initialize the first entry was invisible) and returned the oldest entries (`slice(1, limit + 1)`). | Newest first, plain text, times in the spreadsheet time zone. |
| 10 | `Code.gs:1126-1150, 718`; `appsscript.json:9` | One history row per translated cell with the full original and translated text and the user's email (needing `userinfo.email`). | One row per translation (time, type, languages, cells, characters, source, output, notes); the scope was removed. |
| 12 | `Code.gs:701` | A failed cell was written as "[Translation Error: original text]", replacing the original in replace mode; after Google's daily limit every cell got it (reproduced: 3 of 3 cells). | Failed cells keep their text and are counted in the message; the daily limit stops the job with an explanation. |
| 13 | `Code.gs:213, 232` | HTML entities returned by Google (`&#39;`) were written into cells (reproduced: "It&#39;s bright"). | `contentType: 'text'` plus entity decoding. |
| 14 | `Code.gs:977`; `Sidebar.html:806-840` | "Auto-detect" was offered as a target language. | Auto-detect only as a source; 133 languages with current codes; aliases (zh, iw, fil, English names). |
| 15 | `Code.gs:96-140` | Quick Translate accepted any text as a language code and always wrote into a new column. | Names and codes validated; the Settings output option is used; one run stops cleanly at the time limit. |
| 16 | `Code.gs:766-771` | Formatting copied only in new-sheet mode (text styles only), never for new columns. | Formats and column widths copied to new columns and sheets when "preserve formatting" is on. |
| 17 | `Code.gs:1184-1217` | Translation History created an empty visible sheet when nothing was recorded; clearing it asked twice (sidebar `confirm()`, then a server alert) and `clear()` removed the formatting. | A message when there is no history; one inline confirmation; only contents cleared. |
| 18 | `Code.gs:1082-1124` | `batchTranslate` was never called (their `dead` checker reports it). | Removed. |
| 19 | `Code.gs:1355-1370` | `=TRANSLATE_SHEET()` joined a range into one comma-separated string, translated numbers, returned "#ERROR: …" text and had no `@customfunction` tag. | Ranges translated cell by cell, non-text values pass through, real formula errors, autocomplete help. |
| 20 | `Sidebar.html:928, 980, 1040` | Buttons used the global `event.target`. | The buttons are found by id. |
| 21 | `Sidebar.html:903-960` | Translate used the range captured when the Translate tab was last shown: selecting other cells and clicking Translate translated the old range. | The server translates the current selection; the summary refreshes on Refresh, tab switches and sidebar focus. |
| 23 | `Sidebar.html:1093` | History times were formatted in the browser's time zone and numeric text crashed `substring`. | The server returns formatted plain text. |
| 24 | `Sidebar.html:933-960` | The progress bar jumped from 0 to 100%. | Real progress per chunk, with Stop. |
| 25 | `Sidebar.html:1034-1060` | Detect Language only said "see the dialog". | Results listed in the sidebar. |
| 26 | `Sidebar.html:1113, 1246` | `confirm()` for clearing history and memory (blocked by the sandboxed iframe in current browsers). | One inline confirmation. |

## New bugs found in the owner's version

| # | Where | Symptom | Fix |
|---|---|---|---|
| N1 | `Code.gs:1278-1291` vs `693` | On a spreadsheet that was never configured `getSettings` returned `enableHistory: false` and `preserveFormatting: false` (they compared with `=== 'true'` on a missing property), so the Settings dialog showed "history off" while history was being recorded (reproduced). | Missing settings default to on; one `getSettings` is used everywhere. |
| N2 | `Code.gs:1293-1313` | Saving the Settings dialog sent no glossary or memory switches, so `saveSettings` reset both to on (reproduced: a glossary switched off came back on). | Only the settings that are passed change. |
| N3 | `Code.gs:454, 522` | Opening the sidebar called the memory statistics, which created (and switched to) the "TranslateFlow Memory" sheet in every spreadsheet (reproduced). | Reading never creates a sheet. |
| N4 | `Code.gs:636-641` | A text remembered before a term was added to the glossary was served from memory and bypassed the glossary. | Texts holding glossary terms are always translated fresh. |
| N5 | `Code.gs:407` | A glossary term was restored as the stored spelling, not the one in the cell ("ACME" came back as "Acme"). | The text exactly as it appears in the cell is restored. |
| N6 | `Code.gs:289-312, 326-340` | The glossary was stored in one document property (9 KB limit): a long glossary failed with Google's raw error; a term over 100 characters was accepted by Add Term and then silently dropped when the list was saved. | Size and term length checked before saving, with a clear message. |
| N7 | `Code.gs:507`; `486` | Remembered texts were written with `setValues`, so a text starting with `=`, `+`, `-` or `@` became a live formula in the memory sheet; the history sheet (which stored the original and translated text) had the same problem. | Everything TranslateFlow writes goes through one guard (apostrophe prefix for text Sheets would interpret). |
| N8 | `Code.gs:1219-1257`; `Sidebar.html:901-915` | A selection of whole columns read every row of the grid; numbers counted as "text cells" against the 2,000-cell cap. | The selection is trimmed to the data; only cells with words count. |
| N9 | `Code.gs:593-600, 646-660` | Repeated texts in one range were translated once per occurrence. | Every distinct text is translated once per run. |
| N10 | `Code.gs:1196-1217` | A user's own sheet named "Translation History" or "TranslateFlow Memory" received TranslateFlow's rows (and Clear Memory emptied it). | TranslateFlow's sheets are recognised by name and header; a sheet of the user's with that name is never written to. |

## Features ported from our review (not in the owner's version)

- **Insert instead of overwrite** for new columns; a new sheet never replaces another; only words are translated, formulas/numbers/dates untouched; formatting and widths copied.
- **Chunked translation** continued by the sidebar with a progress bar, **Stop**, back-off on rate limits, clean stop on the daily quota, long-text splitting, HTML entity decoding. The owner's delimiter batching, the 2,000-cell cap and the 40-cell / 3,000-character chunk limits are kept inside it.
- **Real language detection** (`DETECTLANGUAGE` through a temporary sheet) in place of the keyword guess.
- **In-place warning** with Cancel; inline confirmations instead of `confirm()`.
- **Help dialog**, language list with 133 codes and aliases, last-used languages remembered, **Open history sheet**, live selection refresh.
- A history that stores counts, not texts or e-mail addresses.

## Owner's features kept

Glossary (200 terms, brand names survive translation), translation memory with statistics and Clear Memory, the Settings dialog (opened as a sidebar, as they built it), default languages and output mode, language swap buttons, the Text tab, Quick Translate, the `TRANSLATE_SHEET` formula, the 2,000-cell cap, the delimiter batching, the Glossary and History tabs, the "Guess Language" idea (now backed by real detection).

## Removed from the owner's version

- **Initialize TranslateFlow** menu item and the hidden "TranslateFlow Settings" sheet: nothing needs setting up; settings live in document properties and the history and memory sheets are created hidden on first use. Not broken, but redundant, and it created visible sheets. Sheets from earlier versions ("TranslateFlow Settings", "Translation History") are no longer used and can be deleted.
- **`batchTranslate`** (unused, flagged by the owner's own `dead` checker) and the **Batch Size** setting, which had no effect on anything a user can reach.
- The six-language **keyword guess** (replaced by real detection).
- The **`userinfo.email`** scope and the e-mail column in the history.

## Known limitations

- Translations come from Google Translate through Apps Script, which has a daily limit per Google account; when it is reached TranslateFlow stops and keeps what is done. Machine translations may need review.
- A single run translates at most 2,000 cells with text (the owner's cap, to stay inside the daily quota); select a smaller range and run again.
- Formulas are never translated. In a new sheet they are copied as formulas; in new columns their current values are copied.
- Formatting inside a cell (part of the text bold, links on part of the text) is not kept in translated cells.
- If the sidebar is closed during a large translation it stops; the cells translated so far stay. Starting again creates new columns or a new sheet again.
- The translation memory keeps the original text and its translation in a hidden sheet (up to 5,000 entries); anyone who can edit the spreadsheet can unhide it. Turn it off in the Glossary tab, or clear it, for sensitive data.
- A glossary term is protected by a placeholder; if Google changes the placeholder, the cell is reported ("came back without every protected term intact") and should be checked.
- Language detection uses Google Sheets' `DETECTLANGUAGE` function through a temporary sheet; it checks at most 200 cells and cells Google cannot classify are reported as "not detected".
- `=TRANSLATE_SHEET()` is limited by Google's 30-second custom function limit and does not use the glossary or the memory; use the sidebar for large ranges.

## Manual checklist for real Google Sheets

1. Install the test deployment, open a new spreadsheet and check that **Extensions > TranslateFlow** lists all items before authorizing, that nothing is created in the spreadsheet (no extra sheets, the active sheet does not change when the sidebar opens), and that the sidebar fits 300 px.
2. Enter a table: product names, descriptions with an apostrophe ("It's bright"), prices, dates, an email address, a formula such as `=A3&" set"` and a ZIP code formatted as plain text, with data in the column right of the descriptions.
3. Select the descriptions, translate to Spanish into **new columns**: the column to the right moves over and keeps its data; numbers, dates and the email are copied unchanged; apostrophes look right (no `&#39;`); formulas elsewhere still work (formula preservation, LIVE_TEST_FINDINGS item 1).
4. Translate the same cells into a **new sheet**: "Sheet1 (ES)" appears right after the source sheet; translate again and "Sheet1 (ES) 2" appears. Create a sheet called "Sheet1 (ES)" with notes first: it is not touched.
5. Translate **in place** to French after the warning: only words change and a formula in a neighbouring cell is still a formula; **Edit > Undo** brings the text back.
6. Select a few hundred cells (add some long paragraphs) and translate: the progress bar moves in steps; click **Stop** and check the finished cells stay.
7. Type cell text starting with `=IMPORTXML(...)`, `+cmd` or `-5 apples` and translate it (formula injection, LIVE_TEST_FINDINGS item "injection"): results stay text, the history and memory sheets contain no live formulas.
8. **Glossary**: add a brand name in capitals (ACME), translate a sentence with it (it stays "ACME"); add a term, translate again, and check the previously remembered translation does not bypass it.
9. **Memory**: translate the same column twice; the second message says the texts came from translation memory; Clear Memory empties it.
10. **Detect Language of Selection** on English and Spanish cells lists both languages; no temporary sheet remains and the active sheet is the one you started on.
11. Type `=TRANSLATE_SHEET(B2:B5, "de")` in an empty cell: four German translations fill four cells.
12. Open **Translation History**: one row per translation with times in the spreadsheet's time zone (change File > Settings > Time zone and reopen); turn history off in **Settings** and translate again: no new row. Save Settings with the glossary switched off: it stays off.
13. Try it from an account other than yours (a shared spreadsheet, editor access) and from a consumer @gmail.com account; the add-on needs only the two scopes listed in the README.
