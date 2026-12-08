# TranslateFlow

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

TranslateFlow is a Google Sheets add-on that enables seamless translation of text within your spreadsheets. Leveraging Google Translate's capabilities, it allows users to translate individual cells, ranges, or entire sheets into various languages. This tool is invaluable for international teams, multilingual data management, and anyone needing quick and accurate translations directly within their Google Sheets workflow.

## 2. Core Features

*   **In-Sheet Translation:**
    *   Translate text in selected cells or ranges directly within your Google Sheet.
    *   Option to translate in place or output translations to a new column/sheet.
*   **Language Detection:**
    *   Automatically detect the source language of the text.
    *   Allow users to manually specify source and target languages.
*   **Do-Not-Translate Glossary:**
    *   List the terms that must survive translation unchanged — brand names, product names, codes.
    *   Each occurrence is replaced with a placeholder token before the text reaches Google Translate and restored afterwards, so the translator never sees the term.
    *   Matching is case-insensitive and respects word boundaries; longer terms win over shorter ones, so "Acme Cloud" is protected as a unit rather than as "Acme" plus a translated "Cloud".
    *   Best-effort by nature: if a token does not survive the round trip, the run reports how many cells came back without every protected term intact rather than pretending the protection held. A cell that already contains text shaped like a protection marker is translated without glossary protection and counted separately.
    *   Holds up to 200 terms, stored per document.
*   **Translation Memory:**
    *   Every translated string is remembered per language pair in a hidden `TranslateFlow Memory` sheet, so a string that repeats across a sheet or across runs is not sent to Google Translate again.
    *   The run reports how many cells came from memory. The memory can be inspected, refreshed or cleared from the Glossary tab, and is capped at 5,000 entries with the oldest dropped first.
*   **Batch Translation:**
    *   Translate large volumes of text efficiently. Cells are joined with a delimiter so one API call covers up to 40 cells, and a run is capped at 2,000 cells with text to stay inside the Google Translate quota and the six-minute script limit.
*   **Language Coverage:**
    *   Around 90 languages, including Yoruba, Igbo, Hausa, Swahili, Amharic, Somali, Zulu, Xhosa, Shona and Chichewa alongside the major European and Asian languages.
*   **Custom Function:**
    *   Provides a custom Google Sheets function (e.g., `=TRANSLATE_SHEET(A1, "es")`) for on-demand cell-level translation.

## 3. Technical Stack

*   **Backend:** Google Apps Script, leveraging the built-in `LanguageApp.translate()` service.
*   **Frontend:** A sidebar built with HTML Service for configuring translation options (source/target languages, output location).
*   **Data Storage:** Everything stays inside the user's own spreadsheet. Translation history and the translation memory live in hidden sheets of the active spreadsheet; the glossary and preferences live in that document's properties. Nothing is sent anywhere except to Google's own translation service.

## 4. Implementation Roadmap

### Phase 1: Basic Cell/Range Translation (MVP)
*   Implement the core functionality of translating text in selected cells or ranges.
*   Create a simple sidebar UI for selecting source/target languages and initiating translation.

### Phase 2: Custom Function & Batch Translation
*   Add a custom Google Sheets function for direct cell translation.
*   Optimize for batch translation of larger datasets.

### Phase 3: Language Detection & Glossary
*   Enhance automatic language detection.
*   Explore a simple glossary feature for consistent translation of key terms.

### Phase 4: Integration with Google Docs/Slides
*   Explore features to translate content in linked Google Docs or Slides directly from the sheet.

## 5. Market and Competition

*   **Target Audience:** International businesses, data analysts working with multilingual data, educators, and anyone needing quick translations.
*   **Key Competitors:** Google Sheets has a built-in `GOOGLETRANSLATE` function, but TranslateFlow aims to provide a more integrated and user-friendly experience with batch processing and UI controls. Some third-party translation add-ons exist.
*   **Competitive Advantage:**
    *   **Simplicity:** Easy to use, with a simple and intuitive interface.
    *   **Efficiency:** Streamlines the translation workflow within Google Sheets.
    *   **Cost-Effective:** A free solution leveraging Google's translation services.

## 6. Go-To-Market Strategy

*   **Positioning:** "Break language barriers in your spreadsheets."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials on managing multilingual data and how TranslateFlow can facilitate international collaboration.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **`LanguageApp.translate()` quotas:** Google Apps Script's `LanguageApp` has daily translation character limits. For very high-volume translation, users might hit these limits.
    *   **Script runtime:** Translating extremely large datasets could be slow.
*   **Important Considerations:**
    *   Translation quality is dependent on Google Translate's capabilities.
    *   The add-on should provide clear feedback to the user regarding translation progress and any quota limitations.
