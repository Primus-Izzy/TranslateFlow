# Changelog

## 1.1.0 - 2026-12-08

### Fixed

- "New Column" wrote over the columns next to the selection, destroying their data, and replaced the translated header row with "Translated (XX)" labels. Columns are now inserted, so nothing is overwritten.
- "New Sheet" cleared an existing sheet named like "Products_ES". A new sheet with a free name is created instead.
- Every cell was converted to text and translated: numbers became text, dates became date strings, TRUE/FALSE were translated, formulas were replaced by their values and codes such as 00123 were sent to the translator. Only cells with words are translated now.
- The Text tab guessed the source language from a few common words and skipped text it thought was already in the target language ("a cat" to Portuguese came back unchanged). Google Translate now recognizes the language.
- Settings, history and translation memory were created as visible sheets in the middle of a translation, switching the active sheet; opening the sidebar created the memory sheet. TranslateFlow's sheets are created hidden when first needed and the active sheet never changes. A sheet of yours with the same name is never written to.
- A spreadsheet that was never configured showed history and formatting as "off" while history was being recorded.
- Saving the Settings dialog switched the glossary and memory back on.
- The History tab never loaded (dates cannot be sent to the sidebar), the first history row was read as a header, and the oldest entries were shown instead of the newest.
- Large selections wrote everything at the end and lost it on a timeout; rate limits were not retried; long texts were not split; HTML entities returned by Google Translate (such as `&#39;`) were written into cells; failed cells were replaced by "[Translation Error: ...]" (every remaining cell after the daily limit).
- A text remembered before a term was added to the glossary bypassed the glossary; glossary terms came back in the stored spelling instead of the spelling in the cell; a very long glossary or term failed with a raw error; remembered and recorded text that started with `=`, `+`, `-` or `@` became a live formula.
- Repeated texts in one range were translated once per occurrence; whole-column selections read every row and counted numbers as text.
- The sidebar translated the range that was selected when the tab was last shown, not the current selection; buttons relied on the browser's global `event`; the progress bar jumped from 0 to 100%; `confirm()` dialogs (blocked in sidebars) were used for clearing history and memory; Detect Language only said "see the dialog".
- "Auto-detect" could be chosen as the target language.
- Quick Translate accepted any text as a language code.
- Clearing the history asked twice and also cleared the sheet's formatting; the Translation History menu item created an empty sheet.
- `=TRANSLATE_SHEET()` joined ranges into one comma-separated text, translated numbers and returned errors as text.

### Added

- Insert-instead-of-overwrite output (new columns), a new sheet that never replaces another, and copying of cell formatting and column widths to new columns and sheets.
- Translation in time-limited batches continued by the sidebar, with a real progress bar and Stop; finished cells are kept when stopping or when the daily limit is reached; automatic back-off on rate limits.
- Real language detection with Google Sheets' `DETECTLANGUAGE`, shown in the sidebar and from the menu.
- A warning with Cancel before translating in place; inline confirmations.
- A Help dialog, 133 languages with their current codes (names and older codes such as zh, iw, fil are accepted), the last-used languages remembered, "Open history sheet", live selection refresh.
- Glossary of terms that are never translated, a translation memory with statistics and Clear Memory, the Settings dialog and the Text tab (all built on the owner's remediation of 1.0.0).
- `appsscript.json` with the narrowest scopes, unit tests and browser tests.

### Changed

- The history records one row per translation (time, type, languages, cells, characters, source, output, notes) in a hidden "TranslateFlow History" sheet instead of one row per cell with the full texts and the user's email address.
- Translation memory entries and history are written as text; every translation is checked against what Sheets would interpret as a formula, number or date.
- One run translates at most 2,000 cells with text (unchanged from the owner's remediation); the limit is explained before anything is written.
- The `userinfo.email` scope is no longer requested.

### Removed

- **Initialize TranslateFlow** and the hidden "TranslateFlow Settings" sheet: nothing needs to be set up (settings live in the spreadsheet's properties, the history and memory sheets are created on first use). Sheets from earlier versions ("TranslateFlow Settings", "Translation History") are no longer used and can be deleted.
- The unused `batchTranslate` function and the **Batch Size** setting, which had no effect.
- The six-language keyword guess ("Guess Language (keyword check)"), replaced by real detection.

## 1.0.0

- Original release: sidebar to translate a selection into a new column, a new sheet or in place, text translation, language detection, history, settings and the `TRANSLATE_SHEET` custom function.
