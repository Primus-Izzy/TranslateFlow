/**
 * TranslateFlow - Translation Service for Google Sheets
 * Seamless translation of text within spreadsheets using Google Translate
 * Author: Isreal Oyarinde
 */

const TRANSLATEFLOW_VERSION = '1.1.0';
const HISTORY_SHEET_NAME = 'TranslateFlow History';
const HISTORY_HEADERS = ['Time', 'Type', 'From language', 'To language', 'Cells translated', 'Characters sent', 'Source', 'Output', 'Notes'];
const MAX_TEXT_LENGTH = 20000;
const DETECT_SAMPLE_SIZE = 200;

function onInstall(e) {
  onOpen(e);
}

/**
 * Builds the add-on menu. It does nothing else, so it also works before the add-on has been
 * authorized in this spreadsheet (AuthMode.NONE).
 * @param {GoogleAppsScript.Events.SheetsOnOpen} e
 */
function onOpen(e) {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('Open TranslateFlow', 'openSidebar')
    .addSeparator()
    .addItem('Quick Translate Selection', 'quickTranslateSelection')
    .addItem('Detect Language of Selection', 'autoDetectLanguage')
    .addSeparator()
    .addItem('Translation History', 'viewTranslationHistory')
    .addItem('Settings', 'openSettings')
    .addItem('Help', 'openHelp')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('TranslateFlow - Translation Tool');
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setTitle('TranslateFlow Settings');
  SpreadsheetApp.getUi().showSidebar(html);
}

function openHelp() {
  const template = HtmlService.createTemplateFromFile('Help');
  template.version = TRANSLATEFLOW_VERSION;
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(600).setHeight(560), 'TranslateFlow Help');
}

/**
 * Menu: translates the selection into a language typed by the user, using the output option
 * from Settings.
 */
function quickTranslateSelection() {
  const ui = SpreadsheetApp.getUi();
  try {
    const settings = getSettings();
    const selection = getCurrentSelection();
    if (!selection.success || !selection.textCells) {
      ui.alert('Quick Translate', 'The selected cells (' + (selection.range || 'none') + ') have no text to translate. Numbers, dates, formulas, email addresses and links are not translated.', ui.ButtonSet.OK);
      return;
    }
    const preferred = normalizeLanguage_(PropertiesService.getUserProperties().getProperty('TF_LAST_TARGET'), false) || settings.defaultTargetLanguage;
    const response = ui.prompt('Quick Translate',
      'Translate ' + plural_(selection.textCells, 'text cell') + ' in ' + selection.sheetName + '!' + selection.range + ' ' + OUTPUT_MODES[settings.outputMode] + '.\n\n' +
      'Type the language to translate into (a name such as Spanish or a code such as es). Leave it empty for ' + languageName_(preferred) + '.',
      ui.ButtonSet.OK_CANCEL);
    if (response.getSelectedButton() !== ui.Button.OK) return;
    const typed = response.getResponseText().trim();
    const target = normalizeLanguage_(typed || preferred, false);
    if (!target) {
      ui.alert('Quick Translate', 'TranslateFlow does not know the language "' + truncate_(typed, 40) + '". Type a name such as Spanish or a code such as es.', ui.ButtonSet.OK);
      return;
    }
    const sheet = SpreadsheetApp.getActiveSheet();
    const job = createJob_(sheet, sheet.getActiveRange(), { targetLanguage: target }, 'Quick translate');
    const result = runJobToEnd_(job, MENU_TIME_MS);
    const message = result.done ? result.message : 'Translated ' + result.translatedCount + ' of ' + result.totalCells +
      ' cells before the time limit of a single menu run. Select the remaining cells and run it again, or use Extensions > TranslateFlow > Open TranslateFlow, which keeps going until everything is translated.';
    ui.alert('Quick Translate', message, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('Quick Translate', errorMessage_(error), ui.ButtonSet.OK);
  }
}

/**
 * Hard cap on how many cells with text one run will translate. LanguageApp is
 * quota-limited, so a large selection is refused up front with a clear message
 * rather than half-translated.
 */
const TF_MAX_CELLS = 2000;

/** Cells joined into a single LanguageApp call. */
const TF_CHUNK_CELLS = 40;

/** Characters joined into a single LanguageApp call. */
const TF_CHUNK_CHARS = 3000;

/** Separator joining cells within one request. */
const TF_DELIMITER = '\n@@@\n';

/** Tolerant split pattern — translation may reflow whitespace around the marker. */
const TF_DELIMITER_PATTERN = /\s*@\s*@\s*@\s*/;

/**
 * Groups text indexes into chunks small enough for one LanguageApp call.
 * Any text that already contains "@@" is translated on its own, so the
 * delimiter can never collide with content.
 */
function buildTranslationChunks_(texts) {
  const chunks = [];
  let current = [];
  let currentChars = 0;

  texts.forEach((text, index) => {
    if (text.indexOf('@@') !== -1) {
      chunks.push([index]); // translate alone — delimiter would be ambiguous
      return;
    }

    const length = text.length + TF_DELIMITER.length;

    if (current.length >= TF_CHUNK_CELLS || (current.length > 0 && currentChars + length > TF_CHUNK_CHARS)) {
      chunks.push(current);
      current = [];
      currentChars = 0;
    }

    current.push(index);
    currentChars += length;
  });

  if (current.length > 0) {
    chunks.push(current);
  }

  return chunks;
}

/**
 * Translates an array of strings using as few LanguageApp calls as possible.
 * A chunk whose result does not split back into the same number of parts is
 * retried cell by cell, so a mangled delimiter never misaligns the output.
 * Returns {results, stopped, stopError, failedError}. `results` has the same
 * length as `texts`: a translation, null when that text failed, or undefined
 * when it was not reached because `deadline` (ms) passed or Google's limits
 * stopped the run (`stopped` is then 'rate', 'daily' or 'language').
 */
function translateTexts_(texts, sourceLanguage, targetLanguage, deadline) {
  const outcome = { results: new Array(texts.length), stopped: '', stopError: '', failedError: '' };
  const chunks = buildTranslationChunks_(texts);

  for (let c = 0; c < chunks.length; c++) {
    if (c > 0 && deadline && Date.now() > deadline) break;
    const chunk = chunks[c];
    let resolved = false;

    if (chunk.length > 1) {
      try {
        const joined = chunk.map(index => texts[index]).join(TF_DELIMITER);
        const translated = translateWithRetry_(joined, sourceLanguage, targetLanguage);
        const parts = translated.split(TF_DELIMITER_PATTERN);

        if (parts.length === chunk.length) {
          chunk.forEach((index, position) => {
            outcome.results[index] = withSpacesOf_(texts[index], parts[position]);
          });
          resolved = true;
        } else {
          console.warn(`Batch split returned ${parts.length} parts for ${chunk.length} cells; falling back to per-cell translation.`);
        }
      } catch (batchError) {
        if (stopsTranslation_(batchError, outcome)) return outcome;
        console.error('Batch translation failed, falling back to per-cell:', batchError);
      }
    }

    if (!resolved) {
      for (let k = 0; k < chunk.length; k++) {
        if (k > 0 && deadline && Date.now() > deadline) return outcome;
        const index = chunk[k];
        try {
          outcome.results[index] = translateText_(texts[index], sourceLanguage, targetLanguage);
        } catch (cellError) {
          if (stopsTranslation_(cellError, outcome)) return outcome;
          console.error('Error translating cell:', cellError);
          outcome.results[index] = null;
          if (!outcome.failedError) outcome.failedError = errorMessage_(cellError);
        }
      }
    }
  }

  return outcome;
}

/** Google's rate limit, daily quota and unsupported languages stop a run instead of failing every remaining cell. */
function stopsTranslation_(error, outcome) {
  const kind = translateErrorKind_(error);
  if (kind === 'other') return false;
  outcome.stopped = kind;
  outcome.stopError = errorMessage_(error);
  return true;
}

/**
 * Glossary
 *
 * Terms that must survive translation unchanged — brand names, product names,
 * codes. Each occurrence is swapped for a placeholder token before the text is
 * sent to Google Translate and swapped back afterwards, so the translator never
 * sees the term and cannot translate it.
 */

const GLOSSARY_KEY = 'TF_GLOSSARY';
const GLOSSARY_MAX_TERMS = 200;
const GLOSSARY_MAX_TERM_LENGTH = 100;

/** Document properties hold at most 9 KB per value. */
const GLOSSARY_MAX_BYTES = 9000;

/** Placeholder shape: XG0GX, XG1GX, ... Restored tolerantly, since translation
 *  can insert spaces around a token or change its case. */
const GLOSSARY_TOKEN_PATTERN = /x\s*g\s*(\d+)\s*g\s*x/gi;

/**
 * Reads the glossary terms stored for this document.
 * @return {Array<string>} Terms, in the order they were added
 */
function getGlossaryTerms_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(GLOSSARY_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.map(String) : [];
  } catch (error) {
    console.error('Error reading glossary:', error);
    return [];
  }
}

/**
 * Returns the glossary for the sidebar.
 * @return {Object} {success, terms}
 */
function getGlossary() {
  return { success: true, terms: getGlossaryTerms_(), maxTerms: GLOSSARY_MAX_TERMS };
}

/**
 * Replaces the whole glossary.
 * @param {Array<string>} terms - Terms that must not be translated
 * @return {Object} Result object
 */
function saveGlossary(terms) {
  try {
    const cleaned = [];
    const seen = {};

    (Array.isArray(terms) ? terms : []).forEach(function (term) {
      const text = String(term == null ? '' : term).trim();
      if (!text) return;
      if (text.length > GLOSSARY_MAX_TERM_LENGTH) return;
      const key = text.toLowerCase();
      if (seen[key]) return;
      seen[key] = true;
      cleaned.push(text);
    });

    if (cleaned.length > GLOSSARY_MAX_TERMS) {
      return {
        success: false,
        message: `The glossary holds at most ${GLOSSARY_MAX_TERMS} terms; you supplied ${cleaned.length}.`
      };
    }

    const json = JSON.stringify(cleaned);
    if (byteLength_(json) > GLOSSARY_MAX_BYTES) {
      return {
        success: false,
        message: 'The glossary is too long to store in the spreadsheet (Google allows about 9,000 characters). Remove some terms or use shorter ones.'
      };
    }

    PropertiesService.getDocumentProperties().setProperty(GLOSSARY_KEY, json);

    return { success: true, message: `Glossary saved with ${cleaned.length} term(s).`, terms: cleaned };

  } catch (error) {
    console.error('Error saving glossary:', error);
    return { success: false, message: 'Failed to save glossary: ' + errorMessage_(error) };
  }
}

/**
 * Adds one term to the glossary.
 * @param {string} term - Term to protect
 * @return {Object} Result object
 */
function addGlossaryTerm(term) {
  const terms = getGlossaryTerms_();
  const text = String(term == null ? '' : term).trim();

  if (!text) {
    return { success: false, message: 'Enter a term first.' };
  }

  if (text.length > GLOSSARY_MAX_TERM_LENGTH) {
    return { success: false, message: `Glossary terms can be at most ${GLOSSARY_MAX_TERM_LENGTH} characters long; this one has ${text.length}.`, terms: terms };
  }

  if (terms.some(function (existing) { return existing.toLowerCase() === text.toLowerCase(); })) {
    return { success: false, message: `"${text}" is already in the glossary.`, terms: terms };
  }

  terms.push(text);
  return saveGlossary(terms);
}

/**
 * Removes one term from the glossary.
 * @param {string} term - Term to stop protecting
 * @return {Object} Result object
 */
function removeGlossaryTerm(term) {
  const text = String(term == null ? '' : term).trim().toLowerCase();
  const terms = getGlossaryTerms_().filter(function (existing) {
    return existing.toLowerCase() !== text;
  });
  return saveGlossary(terms);
}

/**
 * Escapes a term for use inside a regular expression.
 * @param {string} text - Term text
 * @return {string} Escaped text
 */
function escapeRegExp_(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Builds the matchers for the glossary once, longest term first so that
 * "Acme Cloud" wins over "Acme".
 * @param {Array<string>} terms - Glossary terms
 * @return {Array<Object>} [{term, re}]
 */
function buildGlossaryMatchers_(terms) {
  return terms
    .slice()
    .sort(function (a, b) { return b.length - a.length; })
    .map(function (term) {
      const escaped = escapeRegExp_(term);
      // Word boundaries only where the term starts and ends with a word
      // character; a term like "C++" would never match otherwise.
      const prefix = /^\w/.test(term) ? '\\b' : '';
      const suffix = /\w$/.test(term) ? '\\b' : '';
      return { term: term, re: new RegExp(prefix + escaped + suffix, 'gi') };
    });
}

/**
 * Replaces every glossary term in a text with a placeholder token.
 * @param {string} text - Source text
 * @param {Array<Object>} matchers - From buildGlossaryMatchers_
 * @return {Object} {text, tokens: {index: term}, skipped: boolean}
 */
function protectGlossaryTerms_(text, matchers) {
  // A text that already contains something shaped like our token cannot be
  // protected safely, because restoring would corrupt it. Say so rather than
  // risk mangling the cell.
  GLOSSARY_TOKEN_PATTERN.lastIndex = 0;
  if (GLOSSARY_TOKEN_PATTERN.test(text)) {
    return { text: text, tokens: {}, skipped: true };
  }

  let working = String(text);
  const tokens = {};
  let counter = 0;

  matchers.forEach(function (matcher) {
    matcher.re.lastIndex = 0;
    working = working.replace(matcher.re, function (match) {
      const token = 'XG' + counter + 'GX';
      // The text exactly as it appears in the cell, so its capitalisation survives.
      tokens[counter] = match;
      counter++;
      return token;
    });
  });

  return { text: working, tokens: tokens, skipped: false };
}

/**
 * Puts the protected terms back after translation.
 * @param {string} text - Translated text, still holding placeholder tokens
 * @param {Object} tokens - {index: term} from protectGlossaryTerms_
 * @return {Object} {text, restored: number, missing: number}
 */
function restoreGlossaryTerms_(text, tokens) {
  const expected = Object.keys(tokens).length;
  if (expected === 0) return { text: text, restored: 0, missing: 0 };

  const found = {};
  GLOSSARY_TOKEN_PATTERN.lastIndex = 0;

  const restoredText = String(text).replace(GLOSSARY_TOKEN_PATTERN, function (match, index) {
    if (!Object.prototype.hasOwnProperty.call(tokens, index)) return match;
    found[index] = true;
    return tokens[index];
  });

  const restored = Object.keys(found).length;
  return { text: restoredText, restored: restored, missing: expected - restored };
}

/**
 * Translation memory
 *
 * Every translated string is remembered per language pair, so a string that
 * repeats across a sheet — or across runs — is not sent to Google Translate
 * again. Stored in a hidden sheet so it survives and can be inspected.
 */

const MEMORY_SHEET_NAME = 'TranslateFlow Memory';
const MEMORY_HEADERS = ['Source Language', 'Target Language', 'Source Text', 'Translation', 'Saved'];
const MEMORY_MAX_ROWS = 5000;

/**
 * The memory sheet with its header row, or null when it does not exist (and
 * `create` is false) or a sheet of the user's own has that name.
 * @return {Sheet} The memory sheet
 */
function getMemorySheet_(create) {
  return ownSheet_(MEMORY_SHEET_NAME, MEMORY_HEADERS, create, '#673ab7');
}

/**
 * Loads the stored translations for one language pair in a single read.
 * @param {string} sourceLanguage - Source language code, or 'auto'
 * @param {string} targetLanguage - Target language code
 * @return {Object} {sourceText: translation}
 */
function loadTranslationMemory_(sourceLanguage, targetLanguage) {
  const sheet = getMemorySheet_(false);
  if (!sheet) return {};
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return {};

  // One batched read of the whole memory.
  const rows = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  const map = {};

  rows.forEach(function (row) {
    if (String(row[0]) !== String(sourceLanguage)) return;
    if (String(row[1]) !== String(targetLanguage)) return;
    if (row[2] === '' || row[3] === '') return;
    map[String(row[2])] = String(row[3]);
  });

  return map;
}

/**
 * Appends new translations to the memory in one write, trimming the oldest
 * entries when the sheet grows past its cap. Texts are written as text, so a
 * remembered string that starts with = + - or @ never becomes a formula.
 * @param {Array<Array>} entries - [sourceLang, targetLang, sourceText, translation]
 */
function saveTranslationMemory_(entries) {
  if (!entries || entries.length === 0) return;

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    console.warn('TranslateFlow could not update the translation memory: another user is writing to it.');
    return;
  }
  try {
    const sheet = getMemorySheet_(true);
    if (!sheet) return;
    const now = new Date();
    const rows = entries.map(function (entry) {
      return [entry[0], entry[1], toCellInput_(entry[2], false), toCellInput_(entry[3], false), now];
    });

    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, MEMORY_HEADERS.length).setValues(rows);

    const lastRow = sheet.getLastRow();
    if (lastRow - 1 > MEMORY_MAX_ROWS) {
      sheet.deleteRows(2, lastRow - 1 - MEMORY_MAX_ROWS);
    }
  } catch (error) {
    console.error('Error saving translation memory:', error);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Reports how much is stored in the translation memory. Reading it never
 * creates the memory sheet.
 * @return {Object} {success, entries, pairs}
 */
function getTranslationMemoryStats() {
  try {
    const sheet = getMemorySheet_(false);
    if (!sheet || sheet.getLastRow() <= 1) {
      return { success: true, entries: 0, pairs: [] };
    }

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().filter(function (row) {
      return row[0] !== '';
    });
    const counts = {};

    rows.forEach(function (row) {
      const key = languageName_(String(row[0])) + ' → ' + languageName_(String(row[1]));
      counts[key] = (counts[key] || 0) + 1;
    });

    return {
      success: true,
      entries: rows.length,
      pairs: Object.keys(counts).map(function (key) { return { pair: key, count: counts[key] }; })
    };

  } catch (error) {
    console.error('Error reading translation memory stats:', error);
    return { success: false, message: 'Failed to read translation memory: ' + errorMessage_(error) };
  }
}

/**
 * Empties the translation memory.
 * @return {Object} Result object
 */
function clearTranslationMemory() {
  try {
    const sheet = getMemorySheet_(false);
    if (!sheet || sheet.getLastRow() <= 1) {
      return { success: true, message: 'The translation memory is already empty.' };
    }

    sheet.getRange(2, 1, sheet.getLastRow() - 1, MEMORY_HEADERS.length).clearContent();

    return { success: true, message: 'Translation memory cleared.' };

  } catch (error) {
    console.error('Error clearing translation memory:', error);
    return { success: false, message: 'Failed to clear translation memory: ' + errorMessage_(error) };
  }
}

/**
 * Translates a range of a sheet ({sheetName, sourceRange, sourceLanguage,
 * targetLanguage, outputMode, preserveFormatting, useGlossary, useMemory}).
 * Translates for about 25 seconds and returns the progress; while `done` is
 * false, call continueTranslation(result.job) to go on.
 */
function translateRange(translationData) {
  return runSafely_(function () {
    const data = translationData || {};
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = data.sheetName ? spreadsheet.getSheetByName(String(data.sheetName)) : spreadsheet.getActiveSheet();

    if (!sheet) {
      throw userError_('Sheet not found.');
    }

    let sourceRange;
    try {
      sourceRange = sheet.getRange(String(data.sourceRange || ''));
    } catch (error) {
      throw userError_('"' + data.sourceRange + '" is not a valid range on "' + sheet.getName() + '".');
    }
    return processChunk_(createJob_(sheet, sourceRange, data, 'Range'), CHUNK_TIME_MS);
  });
}

/**
 * Translates the cells selected right now (same options as translateRange,
 * without sheetName and sourceRange).
 */
function translateSelection(options) {
  return runSafely_(function () {
    const sheet = SpreadsheetApp.getActiveSheet();
    return processChunk_(createJob_(sheet, sheet.getActiveRange(), options || {}, 'Selection'), CHUNK_TIME_MS);
  });
}

/**
 * Continues a translation started by translateSelection or translateRange.
 * @param {Object} job the `job` returned by the previous call
 */
function continueTranslation(job) {
  return runSafely_(function () {
    return processChunk_(restoreJob_(job), CHUNK_TIME_MS);
  });
}

/** Turns the add-on's own validation messages into {success: false, message}; real bugs still throw. */
function runSafely_(work) {
  try {
    return work();
  } catch (error) {
    if (error && error.userFacing) return { success: false, message: error.message };
    throw error;
  }
}

/**
 * Translates text typed in the sidebar's Text tab. The glossary applies here
 * too; "Auto-detect" lets Google Translate recognise the language.
 */
function translateText(text, sourceLanguage, targetLanguage) {
  const value = String(text === null || text === undefined ? '' : text);
  if (!value.trim()) {
    return { success: false, message: 'No text to translate.' };
  }
  if (value.length > MAX_TEXT_LENGTH) {
    return { success: false, message: 'The text has ' + value.length + ' characters. Translate up to ' + MAX_TEXT_LENGTH + ' characters at a time.' };
  }
  const source = normalizeLanguage_(sourceLanguage || 'auto', true);
  if (!source) {
    return { success: false, message: 'Unknown source language "' + truncate_(String(sourceLanguage), 30) + '".' };
  }
  const target = normalizeLanguage_(targetLanguage, false);
  if (!target) {
    return { success: false, message: 'Choose a language to translate into.' };
  }

  // Skip translation if source and target are the same
  if (source === target) {
    return {
      success: true,
      originalText: value,
      translatedText: value,
      sourceLanguage: source,
      targetLanguage: target,
      sourceName: languageName_(source),
      targetName: languageName_(target),
      skipped: true
    };
  }

  const matchers = getSettings().useGlossary ? buildGlossaryMatchers_(getGlossaryTerms_()) : [];
  const guarded = matchers.length ? protectGlossaryTerms_(value, matchers) : { text: value, tokens: {}, skipped: false };
  let translated;
  try {
    translated = translateText_(guarded.text, source, target);
  } catch (error) {
    return { success: false, message: describeTranslateError_(error) };
  }
  const restored = restoreGlossaryTerms_(translated, guarded.tokens);
  const protectedTerms = Object.keys(guarded.tokens).length;
  rememberLanguages_(source, target);
  logHistory_({
    type: 'Text',
    source: source,
    target: target,
    cells: 1,
    characters: value.length,
    from: 'Sidebar text box',
    to: 'Sidebar',
    notes: protectedTerms ? 'glossary terms kept: ' + protectedTerms : ''
  });

  return {
    success: true,
    originalText: value,
    translatedText: restored.text,
    sourceLanguage: source,
    targetLanguage: target,
    sourceName: languageName_(source),
    targetName: languageName_(target),
    glossaryTerms: protectedTerms,
    glossaryMissing: restored.missing,
    skipped: false
  };
}

function describeTranslateError_(error) {
  const kind = translateErrorKind_(error);
  if (kind === 'daily') return 'Google\'s daily translation limit for your account has been reached. Try again tomorrow.';
  if (kind === 'rate') return 'Google Translate is busy. Try again in a minute.';
  if (kind === 'language') return 'Google Translate could not translate between these languages: ' + errorMessage_(error);
  return 'Translation failed: ' + errorMessage_(error);
}

/**
 * Detects the languages of the selected text cells with Google Sheets'
 * DETECTLANGUAGE function (up to 200 cells), the same detection Google uses.
 */
function detectSelectionLanguages() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const range = sheet.getActiveRange();
  const block = range ? dataPart_(sheet, range) : null;
  if (!block) {
    return { success: false, message: 'Select cells with text to detect their language.' };
  }
  const values = block.getValues();
  const formulas = block.getFormulas();
  const refs = [];
  let totalText = 0;
  values.forEach((row, i) => row.forEach((value, j) => {
    if (cellKind_(value, formulas[i][j]) !== 'text') return;
    totalText++;
    if (refs.length < DETECT_SAMPLE_SIZE) refs.push(columnLetter_(block.getColumn() + j) + (block.getRow() + i));
  }));
  const where = sheet.getName() + '!' + block.getA1Notation();
  if (!refs.length) {
    return { success: false, message: 'There is no text to check in ' + where + '.' };
  }
  const counts = {};
  let undetected = 0;
  detectLanguages_(sheet, refs).forEach(code => {
    if (code) counts[code] = (counts[code] || 0) + 1;
    else undetected++;
  });
  const languages = Object.keys(counts).map(code => ({
    code: code,
    name: languageName_(code),
    count: counts[code],
    percent: Math.round(counts[code] * 100 / refs.length)
  })).sort((a, b) => b.count - a.count);
  const checked = refs.length < totalText ? 'Checked ' + refs.length + ' of ' + totalText + ' text cells' : 'Checked ' + plural_(totalText, 'text cell');
  let message;
  if (!languages.length) {
    message = 'Google Sheets could not detect the language of the text in ' + where + '.';
  } else {
    message = checked + ' in ' + where + ':\n\n' + languages.map(language =>
      language.name + ': ' + plural_(language.count, 'cell') + ' (' + language.percent + '%)').join('\n') +
      (undetected ? '\nNot detected: ' + plural_(undetected, 'cell') : '');
  }
  return { success: true, range: where, checked: refs.length, totalText: totalText, undetected: undetected, languages: languages, message: message };
}

/** Runs DETECTLANGUAGE on cells through a temporary sheet that is deleted again. */
function detectLanguages_(sheet, refs) {
  const ss = sheet.getParent();
  const temp = ss.insertSheet(uniqueSheetName_(ss, 'TranslateFlow language check'));
  try {
    sheet.activate();
    const prefix = '\'' + sheet.getName().replace(/'/g, '\'\'') + '\'!';
    const range = temp.getRange(1, 1, refs.length, 1);
    range.setFormulas(refs.map(ref => ['=DETECTLANGUAGE(' + prefix + ref + ')']));
    let results = [];
    for (let attempt = 0; attempt < 5; attempt++) {
      SpreadsheetApp.flush();
      results = range.getValues().map(row => String(row[0]).trim());
      if (!results.some(value => /^loading/i.test(value))) break;
      Utilities.sleep(800);
    }
    return results.map(value => (value && !/^(#|loading)/i.test(value) ? normalizeLanguage_(value, false) || value : null));
  } finally {
    ss.deleteSheet(temp);
    sheet.activate();
  }
}

/**
 * Menu: shows the languages of the selected cells.
 */
function autoDetectLanguage() {
  const ui = SpreadsheetApp.getUi();
  try {
    ui.alert('Detect Language', detectSelectionLanguages().message, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('Detect Language', 'Language detection failed: ' + errorMessage_(error), ui.ButtonSet.OK);
  }
}

// ---------------------------------------------------------------------------
// History
// ---------------------------------------------------------------------------

function isOwnSheet_(sheet) {
  const name = sheet.getName();
  return name === HISTORY_SHEET_NAME || name === MEMORY_SHEET_NAME;
}

/**
 * One of TranslateFlow's own hidden sheets (history, memory). It is created
 * hidden on first use when `create` is true, without switching away from the
 * user's sheet. A sheet with the same name that holds other data is never
 * written to: null is returned instead.
 */
function ownSheet_(name, headers, create, color) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (sheet) {
    if (sheet.getLastRow() === 0) return create ? initOwnSheet_(sheet, headers, color) : null;
    if (sheet.getMaxColumns() < headers.length) return null;
    const header = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    return header.every((value, i) => String(value) === headers[i]) ? sheet : null;
  }
  if (!create) return null;
  const active = ss.getActiveSheet();
  sheet = initOwnSheet_(ss.insertSheet(name, ss.getNumSheets()), headers, color);
  sheet.hideSheet();
  active.activate();
  return sheet;
}

function initOwnSheet_(sheet, headers, color) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground(color).setFontColor('white');
  sheet.setFrozenRows(1);
  return sheet;
}

/** Adds one row per translation to the history sheet (when history is on). */
function logHistory_(entry) {
  try {
    if (!getSettings().enableHistory) return;
    const lock = LockService.getDocumentLock();
    if (!lock.tryLock(5000)) return;
    try {
      const sheet = ownSheet_(HISTORY_SHEET_NAME, HISTORY_HEADERS, true, '#34a853');
      if (!sheet) return;
      sheet.appendRow([new Date(), entry.type, languageName_(entry.source), languageName_(entry.target), entry.cells, entry.characters, entry.from, entry.to, entry.notes]
        .map(value => toCellInput_(value, false)));
      sheet.getRange(sheet.getLastRow(), 1).setNumberFormat('yyyy-mm-dd hh:mm');
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    console.warn('TranslateFlow could not update the history: ' + errorMessage_(error));
  }
}

/**
 * The most recent translations, newest first, as plain text (times in the
 * spreadsheet's time zone).
 * @param {number=} limit
 */
function getTranslationHistory(limit) {
  const max = clampInt_(limit, 20, 1, 200);
  const enabled = getSettings().enableHistory;
  const sheet = ownSheet_(HISTORY_SHEET_NAME, HISTORY_HEADERS, false);
  if (!sheet || sheet.getLastRow() < 2) return { success: true, history: [], enabled: enabled };
  const count = Math.min(max, sheet.getLastRow() - 1);
  const rows = sheet.getRange(sheet.getLastRow() - count + 1, 1, count, HISTORY_HEADERS.length).getValues();
  const timeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return {
    success: true,
    enabled: enabled,
    history: rows.reverse().filter(row => row[0] !== '').map(row => ({
      time: isDate_(row[0]) ? Utilities.formatDate(row[0], timeZone, 'MMM d, yyyy HH:mm') : String(row[0]),
      type: String(row[1]),
      from: String(row[2]),
      to: String(row[3]),
      cells: Number(row[4]) || 0,
      characters: Number(row[5]) || 0,
      source: String(row[6]),
      output: String(row[7]),
      notes: String(row[8])
    }))
  };
}

/**
 * Shows the history sheet (sidebar button).
 */
function openHistorySheet() {
  const sheet = ownSheet_(HISTORY_SHEET_NAME, HISTORY_HEADERS, false);
  if (!sheet || sheet.getLastRow() < 2) {
    return {
      success: false,
      message: 'No translations have been recorded in this spreadsheet yet.' + (getSettings().enableHistory ? '' : ' History is turned off in Settings.')
    };
  }
  sheet.showSheet();
  sheet.activate();
  return { success: true, message: 'Opened the "' + HISTORY_SHEET_NAME + '" sheet.' };
}

/**
 * Menu: shows the history sheet.
 */
function viewTranslationHistory() {
  const result = openHistorySheet();
  if (!result.success) {
    const ui = SpreadsheetApp.getUi();
    ui.alert('Translation History', result.message, ui.ButtonSet.OK);
  }
}

/**
 * Clears the recorded history (the header row and the formatting stay). The
 * sidebar asks for confirmation first.
 */
function clearTranslationHistory() {
  const sheet = ownSheet_(HISTORY_SHEET_NAME, HISTORY_HEADERS, false);
  if (sheet && sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, HISTORY_HEADERS.length).clearContent();
  return { success: true, message: 'Translation history cleared.' };
}

// ---------------------------------------------------------------------------
// Selection and sidebar data
// ---------------------------------------------------------------------------

/**
 * Describes the selected cells: how many hold text to translate, formulas and
 * other values.
 */
function getCurrentSelection() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const range = sheet.getActiveRange();
  if (!range) return { success: false, message: 'Select the cells you want to translate.' };
  const info = {
    success: true,
    sheetName: sheet.getName(),
    range: range.getA1Notation(),
    totalCells: range.getNumRows() * range.getNumColumns(),
    textCells: 0,
    formulaCells: 0,
    otherCells: 0,
    sampleText: '',
    ownSheet: isOwnSheet_(sheet)
  };
  const block = dataPart_(sheet, range);
  if (!block) return info;
  const values = block.getValues();
  const formulas = block.getFormulas();
  values.forEach((row, i) => row.forEach((value, j) => {
    const kind = cellKind_(value, formulas[i][j]);
    if (kind === 'text') {
      info.textCells++;
      if (!info.sampleText) info.sampleText = truncate_(String(value).trim(), 100);
    } else if (kind === 'formula') {
      info.formulaCells++;
    } else if (kind !== 'blank') {
      info.otherCells++;
    }
  }));
  return info;
}

/**
 * Everything the sidebar needs when it opens, in one call: languages,
 * settings, the languages used last, the selection, the glossary and the
 * translation memory statistics.
 */
function getSidebarData() {
  const settings = getSettings();
  const user = PropertiesService.getUserProperties();
  return {
    languages: getSupportedLanguages().languages,
    settings: settings,
    sourceLanguage: normalizeLanguage_(user.getProperty('TF_LAST_SOURCE'), true) || settings.defaultSourceLanguage,
    targetLanguage: normalizeLanguage_(user.getProperty('TF_LAST_TARGET'), false) || settings.defaultTargetLanguage,
    selection: getCurrentSelection(),
    glossary: getGlossary(),
    memory: getTranslationMemoryStats()
  };
}

function rememberLanguages_(source, target) {
  PropertiesService.getUserProperties().setProperties({ TF_LAST_SOURCE: source, TF_LAST_TARGET: target });
}

// ---------------------------------------------------------------------------
// Settings (document properties are the only settings store)
// ---------------------------------------------------------------------------

const SETTING_KEYS = {
  defaultSourceLanguage: 'TF_DEFAULT_SOURCE_LANGUAGE',
  defaultTargetLanguage: 'TF_DEFAULT_TARGET_LANGUAGE',
  outputMode: 'TF_OUTPUT_MODE',
  preserveFormatting: 'TF_PRESERVE_FORMATTING',
  enableHistory: 'TF_ENABLE_HISTORY',
  useGlossary: 'TF_USE_GLOSSARY',
  useMemory: 'TF_USE_MEMORY'
};

const DEFAULT_SETTINGS = {
  defaultSourceLanguage: 'auto',
  defaultTargetLanguage: 'en',
  outputMode: 'new_column',
  preserveFormatting: true,
  enableHistory: true,
  useGlossary: true,
  useMemory: true
};

function getSettings() {
  const stored = PropertiesService.getDocumentProperties().getProperties();
  // Every switch defaults to on for a document that has never been configured.
  const flag = key => (stored[SETTING_KEYS[key]] === undefined ? DEFAULT_SETTINGS[key] : stored[SETTING_KEYS[key]] === 'true');
  const mode = stored[SETTING_KEYS.outputMode];
  return {
    defaultSourceLanguage: normalizeLanguage_(stored[SETTING_KEYS.defaultSourceLanguage], true) || DEFAULT_SETTINGS.defaultSourceLanguage,
    defaultTargetLanguage: normalizeLanguage_(stored[SETTING_KEYS.defaultTargetLanguage], false) || DEFAULT_SETTINGS.defaultTargetLanguage,
    outputMode: Object.prototype.hasOwnProperty.call(OUTPUT_MODES, mode) ? mode : DEFAULT_SETTINGS.outputMode,
    preserveFormatting: flag('preserveFormatting'),
    enableHistory: flag('enableHistory'),
    useGlossary: flag('useGlossary'),
    useMemory: flag('useMemory')
  };
}

/**
 * Saves settings. Only the settings that are passed change, so the Settings
 * sidebar and the glossary switches never overwrite each other.
 */
function saveSettings(settings) {
  if (!settings || typeof settings !== 'object') {
    return { success: false, message: 'No settings were received.' };
  }
  const current = getSettings();
  const source = settings.defaultSourceLanguage === undefined ? current.defaultSourceLanguage : normalizeLanguage_(settings.defaultSourceLanguage, true);
  if (!source) return { success: false, message: 'Choose a valid default source language.' };
  const target = settings.defaultTargetLanguage === undefined ? current.defaultTargetLanguage : normalizeLanguage_(settings.defaultTargetLanguage, false);
  if (!target) return { success: false, message: 'Choose a valid default language to translate into.' };
  if (source === target) return { success: false, message: 'The default source and target languages must be different.' };
  const mode = settings.outputMode === undefined ? current.outputMode : String(settings.outputMode);
  if (!Object.prototype.hasOwnProperty.call(OUTPUT_MODES, mode)) {
    return { success: false, message: 'Choose where translations go: new columns, in place or a new sheet.' };
  }
  const next = {
    defaultSourceLanguage: source,
    defaultTargetLanguage: target,
    outputMode: mode
  };
  ['preserveFormatting', 'enableHistory', 'useGlossary', 'useMemory'].forEach(key => {
    next[key] = typeof settings[key] === 'boolean' ? settings[key] : current[key];
  });
  const values = {};
  Object.keys(SETTING_KEYS).forEach(key => {
    values[SETTING_KEYS[key]] = String(next[key]);
  });
  PropertiesService.getDocumentProperties().setProperties(values);
  return { success: true, message: 'Settings saved.', settings: next };
}

/**
 * Translates text with Google Translate. Works on a single cell or a range;
 * numbers, dates and cells without words are returned unchanged.
 *
 * @param {string|Array<Array<string>>} text The text or range to translate.
 * @param {string} targetLanguage The language to translate into, such as "es" or "French".
 * @param {string} [sourceLanguage] The language of the text, or "auto" (the default).
 * @return The translated text.
 * @customfunction
 */
function TRANSLATE_SHEET(text, targetLanguage, sourceLanguage) {
  const target = normalizeLanguage_(targetLanguage || 'en', false);
  if (!target) throw new Error('Unknown target language "' + targetLanguage + '". Use a code such as "es".');
  const source = normalizeLanguage_(sourceLanguage || 'auto', true);
  if (!source) throw new Error('Unknown source language "' + sourceLanguage + '". Use a code such as "en" or "auto".');
  const translateOne = value => (typeof value === 'string' && isTranslatable_(value) && source !== target ? translateText_(value, source, target) : value);
  return Array.isArray(text) ? text.map(row => row.map(translateOne)) : translateOne(text);
}

// ---------------------------------------------------------------------------
// Small utilities
// ---------------------------------------------------------------------------

/** An error whose message is meant for the user (a validation message, not a bug). */
function userError_(message) {
  const error = new Error(message);
  error.userFacing = true;
  return error;
}

function columnLetter_(col) {
  let letters = '';
  let n = col;
  while (n > 0) {
    const m = (n - 1) % 26;
    letters = String.fromCharCode(65 + m) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

function uniqueSheetName_(ss, base) {
  const clean = truncate_(String(base), 90);
  let name = clean;
  let n = 2;
  while (ss.getSheetByName(name)) name = clean + ' ' + n++;
  return name;
}

function plural_(count, singular, pluralForm) {
  return count + ' ' + (count === 1 ? singular : pluralForm || singular + 's');
}

function truncate_(text, max) {
  const value = String(text);
  return value.length > max ? value.slice(0, max - 1) + '…' : value;
}

function clampInt_(value, fallback, min, max) {
  const n = Number(value);
  if (value === null || value === undefined || value === '' || !isFinite(n)) return fallback;
  return Math.min(max, Math.max(min, Math.round(n)));
}

function isDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

function byteLength_(text) {
  let bytes = 0;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code < 0x80) {
      bytes += 1;
    } else if (code < 0x800) {
      bytes += 2;
    } else if (code >= 0xD800 && code <= 0xDBFF) {
      bytes += 4;
      i++;
    } else {
      bytes += 3;
    }
  }
  return bytes;
}

function errorMessage_(error) {
  return String(error && error.message ? error.message : error).replace(/^Exception:\s*/, '');
}
