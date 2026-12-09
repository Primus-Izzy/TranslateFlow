# Publishing TranslateFlow on the Google Workspace Marketplace

This guide takes TranslateFlow from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for TranslateFlow and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/TranslateFlow/ |
| Privacy policy | https://primus-izzy.github.io/TranslateFlow/privacy.html |
| Terms of service | https://primus-izzy.github.io/TranslateFlow/terms.html |
| Support | https://github.com/Primus-Izzy/TranslateFlow/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "TranslateFlow" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > TranslateFlow**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `translateflow`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `TranslateFlow` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Reads the selected cells and writes the translations, translated sheets and the history in the spreadsheet where the add-on is used. No other files are accessed. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the TranslateFlow menu, sidebar, dialogs and messages inside Google Sheets. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing TranslateFlow, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "TranslateFlow 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/TranslateFlow/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | TranslateFlow |
| Short description (200 characters max) | Translate selected cells into 133 languages, into new columns, a new sheet or in place. Formulas, numbers and dates stay untouched; a glossary protects brand names. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Office applications |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/TranslateFlow/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/TranslateFlow/privacy.html |
| Support URL | https://github.com/Primus-Izzy/TranslateFlow/issues |

Detailed description to paste:

```text
TranslateFlow translates the text in your spreadsheet with Google Translate. Select cells, choose a language (or let Google detect it) and pick where the translations go: new columns inserted next to the selection, a new sheet with the same layout, or in place after a warning.

Only cells with words are translated. Formulas, numbers, dates, TRUE/FALSE values, email addresses, links and codes are left exactly as they are and copied unchanged to new columns or sheets. In a new sheet, formulas are copied as formulas so they keep working on the translated cells. Cell formatting and column widths can be copied too.

Add brand and product names to the glossary and they come back exactly as written. A translation memory remembers each translated text, so repeated texts are not sent to Google again, which saves your daily translation quota. Large selections (up to 2,000 cells with text per run) are translated in batches with a progress bar and a Stop button, and finished cells are written as it goes. When Google asks to slow down, TranslateFlow waits and continues; when the daily limit is reached, it stops and keeps what is done.

Also included: language detection with Google Sheets' DETECTLANGUAGE, a text box for quick translations, a Quick Translate menu item, the TRANSLATE_SHEET formula for cells and ranges, a history of translations (counts and ranges, not the texts) and settings for default languages and output.

TranslateFlow only accesses the spreadsheet you use it in. Text is translated by Google Translate through Apps Script and is not sent anywhere else. The translation memory keeps translated texts in a hidden sheet of the spreadsheet; it can be switched off or cleared.

Features:
- Translate selected cells into 133 languages with Google Translate
- Automatic source language detection by Google Translate
- Output into inserted columns, a new sheet with the same layout, or in place
- Formulas, numbers, dates, emails, links and codes are never changed
- Glossary: brand and product names that are never translated
- Translation memory: repeated texts are not translated twice (can be switched off or cleared)
- Copies cell formatting and column widths to new columns and sheets
- Batches of up to 2,000 cells with progress bar, Stop and partial results
- Language detection with Google Sheets' DETECTLANGUAGE
- Text tab, Quick Translate menu item and TRANSLATE_SHEET formula
- Translation history (counts and ranges) and per-spreadsheet settings

How to use:
1. Select the cells to translate and choose Extensions > TranslateFlow > Open TranslateFlow.
2. Choose the source language (or Auto-detect) and the language to translate into.
3. Choose new columns, a new sheet or in place, and whether to copy formatting.
4. Click Translate selection and follow the progress bar; Stop keeps what is done.
5. In the Glossary tab, add terms (such as brand names) that must stay unchanged.
6. Use Detect language, the Text Mode tab, Quick Translate or the TRANSLATE_SHEET formula as needed.
7. Review past translations in the History tab and set defaults in Settings.

TranslateFlow is free and open source: https://github.com/Primus-Izzy/TranslateFlow
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
