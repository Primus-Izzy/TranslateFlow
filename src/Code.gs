/**
 * TranslateFlow - Translation Service for Google Sheets
 * Seamless translation of text within spreadsheets using Google Translate
 * Author: Isreal Oyarinde
 */

const SETTINGS_SHEET_NAME = 'TranslateFlow Settings';
const HISTORY_SHEET_NAME = 'Translation History';

function onInstall(e) {
  onOpen(e);
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('Open TranslateFlow', 'openSidebar')
    .addSeparator()
    .addItem('Initialize TranslateFlow', 'initializeTranslateFlow')
    .addItem('Quick Translate Selection', 'quickTranslateSelection')
    .addItem('Guess Language (keyword check)', 'autoDetectLanguage')
    .addSeparator()
    .addItem('Translation History', 'viewTranslationHistory')
    .addItem('Settings', 'openSettings')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('TranslateFlow - Translation Tool')
    .setWidth(450);
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setTitle('TranslateFlow Settings')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function initializeTranslateFlow() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    
    // Create Settings Sheet (hidden)
    const settingsSheet = getOrCreateSheet(SETTINGS_SHEET_NAME);
    if (settingsSheet.getLastRow() <= 1) {
      const settingsHeaders = ['Setting', 'Value', 'Description'];
      settingsSheet.getRange(1, 1, 1, settingsHeaders.length).setValues([settingsHeaders]);
      settingsSheet.getRange(1, 1, 1, settingsHeaders.length).setFontWeight('bold');
      settingsSheet.getRange(1, 1, 1, settingsHeaders.length).setBackground('#4285f4');
      settingsSheet.getRange(1, 1, 1, settingsHeaders.length).setFontColor('white');
      settingsSheet.setFrozenRows(1);
      
      // Default settings
      const defaultSettings = [
        ['default_source_language', 'auto', 'Default source language for translations'],
        ['default_target_language', 'en', 'Default target language for translations'],
        ['output_mode', 'new_column', 'Where to place translations (new_column, replace, new_sheet)'],
        ['preserve_formatting', 'true', 'Preserve cell formatting when translating'],
        ['batch_size', '100', 'Number of cells to translate in each batch'],
        ['enable_history', 'true', 'Save translation history']
      ];
      
      settingsSheet.getRange(2, 1, defaultSettings.length, 3).setValues(defaultSettings);
      settingsSheet.hideSheet();
    }
    
    // Create History Sheet (hidden)
    const historySheet = getOrCreateSheet(HISTORY_SHEET_NAME);
    if (historySheet.getLastRow() <= 1) {
      const historyHeaders = [
        'Timestamp', 'Source Language', 'Target Language', 'Original Text', 
        'Translated Text', 'Source Range', 'Target Range', 'User', 'Confidence'
      ];
      
      historySheet.getRange(1, 1, 1, historyHeaders.length).setValues([historyHeaders]);
      historySheet.getRange(1, 1, 1, historyHeaders.length).setFontWeight('bold');
      historySheet.getRange(1, 1, 1, historyHeaders.length).setBackground('#34a853');
      historySheet.getRange(1, 1, 1, historyHeaders.length).setFontColor('white');
      historySheet.setFrozenRows(1);
      historySheet.hideSheet();
    }
    
    initializeSettings();
    
    SpreadsheetApp.getUi().alert('Success', 'TranslateFlow initialized successfully! You can now translate text in your spreadsheets.', SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error initializing TranslateFlow:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to initialize TranslateFlow: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function quickTranslateSelection() {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    
    if (!range || range.getNumRows() === 0 || range.getNumColumns() === 0) {
      SpreadsheetApp.getUi().alert('Error', 'Please select a range to translate.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    const ui = SpreadsheetApp.getUi();
    const targetLangResponse = ui.prompt('Quick Translate', 
      'Enter target language code (e.g., es, fr, de, ja):', 
      ui.ButtonSet.OK_CANCEL);
    
    if (targetLangResponse.getSelectedButton() === ui.Button.OK) {
      const targetLanguage = targetLangResponse.getResponseText().trim().toLowerCase();
      
      if (!targetLanguage) {
        ui.alert('Error', 'Please enter a valid language code.', ui.ButtonSet.OK);
        return;
      }
      
      const translationData = {
        sourceLanguage: 'auto',
        targetLanguage: targetLanguage,
        sourceRange: range.getA1Notation(),
        outputMode: 'new_column',
        preserveFormatting: true,
        sheetName: sheet.getName()
      };
      
      const result = translateRange(translationData);
      
      if (result.success) {
        ui.alert('Success', `Translation completed! ${result.translatedCount} cells translated.`, ui.ButtonSet.OK);
      } else {
        ui.alert('Error', result.message, ui.ButtonSet.OK);
      }
    }
    
  } catch (error) {
    console.error('Error in quick translate:', error);
    SpreadsheetApp.getUi().alert('Error', 'Translation failed: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Hard cap on how many non-empty cells one run will translate. LanguageApp is
 * quota-limited and Apps Script stops at six minutes, so a large selection is
 * refused up front with a clear message rather than half-translated.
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
 * Returns an array the same length as `texts`; a null entry means that cell failed.
 */
function translateTexts_(texts, sourceLanguage, targetLanguage) {
  const results = new Array(texts.length).fill(null);
  const chunks = buildTranslationChunks_(texts);

  chunks.forEach(chunk => {
    let resolved = false;

    if (chunk.length > 1) {
      try {
        const joined = chunk.map(index => texts[index]).join(TF_DELIMITER);
        const translated = LanguageApp.translate(joined, sourceLanguage, targetLanguage);
        const parts = translated.split(TF_DELIMITER_PATTERN);

        if (parts.length === chunk.length) {
          chunk.forEach((index, position) => {
            results[index] = parts[position].trim();
          });
          resolved = true;
        } else {
          console.warn(`Batch split returned ${parts.length} parts for ${chunk.length} cells; falling back to per-cell translation.`);
        }
      } catch (batchError) {
        console.error('Batch translation failed, falling back to per-cell:', batchError);
      }
    }

    if (!resolved) {
      chunk.forEach(index => {
        try {
          results[index] = LanguageApp.translate(texts[index], sourceLanguage, targetLanguage);
        } catch (cellError) {
          console.error('Error translating cell:', cellError);
          results[index] = null;
        }
      });
    }
  });

  return results;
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
    return Array.isArray(parsed) ? parsed : [];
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
      if (text.length > 100) return;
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

    PropertiesService.getDocumentProperties().setProperty(GLOSSARY_KEY, JSON.stringify(cleaned));

    return { success: true, message: `Glossary saved with ${cleaned.length} term(s).`, terms: cleaned };

  } catch (error) {
    console.error('Error saving glossary:', error);
    return { success: false, message: 'Failed to save glossary: ' + error.message };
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
    working = working.replace(matcher.re, function () {
      const token = 'XG' + counter + 'GX';
      tokens[counter] = matcher.term;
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
const MEMORY_MAX_ROWS = 5000;

/**
 * Ensures the memory sheet exists with its header row.
 * @return {Sheet} The memory sheet
 */
function getMemorySheet_() {
  const sheet = getOrCreateSheet(MEMORY_SHEET_NAME);

  if (sheet.getLastRow() < 1) {
    const headers = ['Source Language', 'Target Language', 'Source Text', 'Translation', 'Saved'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#673ab7').setFontColor('white');
    sheet.setFrozenRows(1);
    sheet.hideSheet();
  }

  return sheet;
}

/**
 * Loads the stored translations for one language pair in a single read.
 * @param {string} sourceLanguage - Source language code, or 'auto'
 * @param {string} targetLanguage - Target language code
 * @return {Object} {sourceText: translation}
 */
function loadTranslationMemory_(sourceLanguage, targetLanguage) {
  const sheet = getMemorySheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return {};

  // One batched read of the whole memory.
  const rows = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  const map = {};

  rows.forEach(function (row) {
    if (String(row[0]) !== String(sourceLanguage)) return;
    if (String(row[1]) !== String(targetLanguage)) return;
    map[String(row[2])] = String(row[3]);
  });

  return map;
}

/**
 * Appends new translations to the memory in one write, trimming the oldest
 * entries when the sheet grows past its cap.
 * @param {Array<Array>} entries - [sourceLang, targetLang, sourceText, translation]
 */
function saveTranslationMemory_(entries) {
  if (!entries || entries.length === 0) return;

  try {
    const sheet = getMemorySheet_();
    const now = new Date();
    const rows = entries.map(function (entry) {
      return [entry[0], entry[1], entry[2], entry[3], now];
    });

    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 5).setValues(rows);

    const lastRow = sheet.getLastRow();
    if (lastRow - 1 > MEMORY_MAX_ROWS) {
      sheet.deleteRows(2, lastRow - 1 - MEMORY_MAX_ROWS);
    }
  } catch (error) {
    console.error('Error saving translation memory:', error);
  }
}

/**
 * Reports how much is stored in the translation memory.
 * @return {Object} {success, entries, pairs}
 */
function getTranslationMemoryStats() {
  try {
    const sheet = getMemorySheet_();
    const lastRow = sheet.getLastRow();

    if (lastRow <= 1) {
      return { success: true, entries: 0, pairs: [] };
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    const counts = {};

    rows.forEach(function (row) {
      const key = String(row[0]) + ' → ' + String(row[1]);
      counts[key] = (counts[key] || 0) + 1;
    });

    return {
      success: true,
      entries: rows.length,
      pairs: Object.keys(counts).map(function (key) { return { pair: key, count: counts[key] }; })
    };

  } catch (error) {
    console.error('Error reading translation memory stats:', error);
    return { success: false, message: 'Failed to read translation memory: ' + error.message };
  }
}

/**
 * Empties the translation memory.
 * @return {Object} Result object
 */
function clearTranslationMemory() {
  try {
    const sheet = getMemorySheet_();
    const lastRow = sheet.getLastRow();

    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 5).clearContent();
    }

    return { success: true, message: 'Translation memory cleared.' };

  } catch (error) {
    console.error('Error clearing translation memory:', error);
    return { success: false, message: 'Failed to clear translation memory: ' + error.message };
  }
}

function translateRange(translationData) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(translationData.sheetName);

    if (!sheet) {
      return { success: false, message: 'Sheet not found.' };
    }

    const sourceRange = sheet.getRange(translationData.sourceRange);
    const values = sourceRange.getValues();
    const formattings = translationData.preserveFormatting ? sourceRange.getTextStyles() : null;

    if (values.length === 0) {
      return { success: false, message: 'No data to translate.' };
    }

    // Collect every cell that actually needs translating, so one pass can be
    // batched instead of calling LanguageApp once per cell.
    const pending = [];
    values.forEach((row, i) => {
      row.forEach((cell, j) => {
        const originalText = cell.toString();
        if (originalText.trim() !== '') {
          pending.push({ row: i, col: j, text: originalText });
        }
      });
    });

    if (pending.length > TF_MAX_CELLS) {
      return {
        success: false,
        message: `That range holds ${pending.length} cells with text. TranslateFlow translates at most ${TF_MAX_CELLS} cells per run to stay inside the Google Translate quota and the 6-minute script limit. Select a smaller range and run it again.`
      };
    }

    // 'auto' is passed to LanguageApp as an empty source language so Google
    // detects it server-side. The built-in stopword guess is only a hint and
    // is not used to decide what gets translated.
    const sourceLanguage = (!translationData.sourceLanguage || translationData.sourceLanguage === 'auto')
      ? ''
      : translationData.sourceLanguage;

    const settings = getSettings();
    const useGlossary = translationData.useGlossary === undefined
      ? settings.useGlossary
      : translationData.useGlossary !== false;
    const useMemory = translationData.useMemory === undefined
      ? settings.useMemory
      : translationData.useMemory !== false;

    const memoryKeySource = sourceLanguage || 'auto';
    const memory = useMemory ? loadTranslationMemory_(memoryKeySource, translationData.targetLanguage) : null;

    const glossaryTerms = useGlossary ? getGlossaryTerms_() : [];
    const matchers = glossaryTerms.length ? buildGlossaryMatchers_(glossaryTerms) : [];

    const translations = new Array(pending.length).fill(null);
    const outstanding = [];   // positions in `pending` still needing translation
    const protectedTexts = [];
    const tokenMaps = [];
    let memoryHits = 0;
    let glossarySkipped = 0;

    pending.forEach((item, index) => {
      if (memory && Object.prototype.hasOwnProperty.call(memory, item.text)) {
        translations[index] = memory[item.text];
        memoryHits++;
        return;
      }

      if (matchers.length) {
        const guarded = protectGlossaryTerms_(item.text, matchers);
        if (guarded.skipped) glossarySkipped++;
        protectedTexts.push(guarded.text);
        tokenMaps.push(guarded.tokens);
      } else {
        protectedTexts.push(item.text);
        tokenMaps.push({});
      }

      outstanding.push(index);
    });

    const fresh = outstanding.length
      ? translateTexts_(protectedTexts, sourceLanguage, translationData.targetLanguage)
      : [];

    // Put the protected terms back, and remember what the machine produced.
    const memoryEntries = [];
    let glossaryUnrestored = 0;

    outstanding.forEach((pendingIndex, position) => {
      const translated = fresh[position];
      if (translated === null || translated === undefined) {
        translations[pendingIndex] = null;
        return;
      }

      const restored = restoreGlossaryTerms_(translated, tokenMaps[position]);
      if (restored.missing > 0) glossaryUnrestored++;

      translations[pendingIndex] = restored.text;

      if (useMemory) {
        memoryEntries.push([
          memoryKeySource,
          translationData.targetLanguage,
          pending[pendingIndex].text,
          restored.text
        ]);
      }
    });

    if (memoryEntries.length) {
      saveTranslationMemory_(memoryEntries);
    }

    // Rebuild the grid, keeping untouched cells as they were.
    const translatedValues = values.map(row => row.map(cell => cell.toString()));
    const translationHistory = [];
    const recordHistory = getSettingValue('enable_history', 'true') === 'true';
    let translatedCount = 0;
    let failedCount = 0;

    pending.forEach((item, index) => {
      const translatedText = translations[index];

      if (translatedText === null || translatedText === undefined) {
        translatedValues[item.row][item.col] = `[Translation Error: ${item.text}]`;
        failedCount++;
        return;
      }

      translatedValues[item.row][item.col] = translatedText;
      translatedCount++;

      if (recordHistory) {
        translationHistory.push({
          timestamp: new Date(),
          sourceLanguage: sourceLanguage || 'auto',
          targetLanguage: translationData.targetLanguage,
          originalText: item.text,
          translatedText: translatedText,
          sourceRange: `${translationData.sourceRange}`,
          targetRange: '', // Will be updated after determining output location
          user: Session.getActiveUser().getEmail(),
          confidence: '' // LanguageApp does not report a confidence score
        });
      }
    });

    // Output translations based on mode
    let outputRange;
    const outputMode = translationData.outputMode || 'new_column';
    
    if (outputMode === 'replace') {
      // Replace original values
      sourceRange.setValues(translatedValues);
      outputRange = sourceRange;
    } else if (outputMode === 'new_column') {
      // Place in adjacent column
      const outputCol = sourceRange.getLastColumn() + 1;
      outputRange = sheet.getRange(sourceRange.getRow(), outputCol, values.length, values[0].length);
      outputRange.setValues(translatedValues);
      
      // Add header if starting from row 1
      if (sourceRange.getRow() === 1) {
        const headerRange = sheet.getRange(1, outputCol, 1, values[0].length);
        const headers = [];
        for (let i = 0; i < values[0].length; i++) {
          headers.push(`Translated (${translationData.targetLanguage.toUpperCase()})`);
        }
        headerRange.setValues([headers]);
        headerRange.setFontWeight('bold');
        headerRange.setBackground('#e8f0fe');
      }
    } else if (outputMode === 'new_sheet') {
      // Create new sheet for translations
      const newSheetName = `${sheet.getName()}_${translationData.targetLanguage.toUpperCase()}`;
      let newSheet;
      
      try {
        newSheet = spreadsheet.getSheetByName(newSheetName);
        if (newSheet) {
          newSheet.clear();
        } else {
          newSheet = spreadsheet.insertSheet(newSheetName);
        }
      } catch (sheetError) {
        newSheet = spreadsheet.insertSheet(`Translations_${Date.now()}`);
      }
      
      outputRange = newSheet.getRange(1, 1, values.length, values[0].length);
      outputRange.setValues(translatedValues);
      
      // Copy formatting if requested
      if (translationData.preserveFormatting && formattings) {
        outputRange.setTextStyles(formattings);
      }
    }
    
    // Update translation history with output range
    if (translationHistory.length > 0 && outputRange) {
      translationHistory.forEach(entry => {
        entry.targetRange = outputRange.getA1Notation();
      });
      saveTranslationHistory(translationHistory);
    }
    
    return {
      success: true,
      message: `Successfully translated ${translatedCount} cells.` +
        (memoryHits ? ` ${memoryHits} came from translation memory and were not re-translated.` : '') +
        (glossaryTerms.length ? ` ${glossaryTerms.length} glossary term(s) were protected from translation.` : '') +
        (glossaryUnrestored ? ` ${glossaryUnrestored} cell(s) came back without every protected term intact — check those cells.` : '') +
        (glossarySkipped ? ` ${glossarySkipped} cell(s) already contained text shaped like a protection marker and were translated without glossary protection.` : '') +
        (failedCount ? ` ${failedCount} cell(s) could not be translated and are marked in the output.` : ''),
      translatedCount: translatedCount,
      failedCount: failedCount,
      memoryHits: memoryHits,
      glossaryTerms: glossaryTerms.length,
      glossaryUnrestored: glossaryUnrestored,
      glossarySkipped: glossarySkipped,
      outputRange: outputRange ? outputRange.getA1Notation() : null,
      outputSheet: outputMode === 'new_sheet' ? (outputRange ? outputRange.getSheet().getName() : null) : sheet.getName()
    };
    
  } catch (error) {
    console.error('Error translating range:', error);
    return { success: false, message: 'Translation failed: ' + error.message };
  }
}

function translateText(text, sourceLanguage, targetLanguage) {
  try {
    if (!text || text.trim() === '') {
      return { success: false, message: 'No text to translate.' };
    }
    
    // Detect source language if auto
    if (sourceLanguage === 'auto') {
      sourceLanguage = detectLanguage(text);
    }
    
    // Skip translation if source and target are the same
    if (sourceLanguage === targetLanguage) {
      return {
        success: true,
        originalText: text,
        translatedText: text,
        sourceLanguage: sourceLanguage,
        targetLanguage: targetLanguage,
        skipped: true
      };
    }
    
    const translatedText = LanguageApp.translate(
      text,
      sourceLanguage === 'auto' ? '' : sourceLanguage,
      targetLanguage
    );
    
    return {
      success: true,
      originalText: text,
      translatedText: translatedText,
      sourceLanguage: sourceLanguage,
      targetLanguage: targetLanguage,
      skipped: false
    };
    
  } catch (error) {
    console.error('Error translating text:', error);
    return { success: false, message: 'Translation failed: ' + error.message };
  }
}

/**
 * Rough language guess based on common function words. This is NOT language
 * detection: it recognises six European languages by stopword and returns
 * 'auto' for everything else. It carries no confidence score and must never be
 * presented as one. Actual translation passes '' to LanguageApp so Google
 * performs the real detection.
 */
function detectLanguage(text) {
  try {
    if (!text || text.trim() === '') {
      return 'auto';
    }

    const cleanText = text.toLowerCase().trim();
    
    // English patterns
    if (/\b(the|and|or|but|is|are|was|were|have|has|had|will|would|could|should)\b/.test(cleanText)) {
      return 'en';
    }
    
    // Spanish patterns
    if (/\b(el|la|los|las|un|una|y|o|pero|es|son|era|fueron|tiene|tendrá)\b/.test(cleanText)) {
      return 'es';
    }
    
    // French patterns
    if (/\b(le|la|les|un|une|et|ou|mais|est|sont|était|ont|aura|avec|dans)\b/.test(cleanText)) {
      return 'fr';
    }
    
    // German patterns
    if (/\b(der|die|das|ein|eine|und|oder|aber|ist|sind|war|haben|wird|mit|von)\b/.test(cleanText)) {
      return 'de';
    }
    
    // Italian patterns
    if (/\b(il|la|lo|gli|le|un|una|e|o|ma|è|sono|era|hanno|avrà|con|di)\b/.test(cleanText)) {
      return 'it';
    }
    
    // Portuguese patterns
    if (/\b(o|a|os|as|um|uma|e|ou|mas|é|são|era|têm|terá|com|de|para)\b/.test(cleanText)) {
      return 'pt';
    }
    
    // Default to auto-detect if no patterns match
    return 'auto';
    
  } catch (error) {
    console.error('Error detecting language:', error);
    return 'auto';
  }
}

function autoDetectLanguage() {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    
    if (!range || range.getNumRows() === 0 || range.getNumColumns() === 0) {
      SpreadsheetApp.getUi().alert('Error', 'Please select a range to analyze.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    const values = range.getValues();
    const languageDetections = {};
    let totalCells = 0;
    
    // Analyze text in selected range
    values.forEach(row => {
      row.forEach(cell => {
        const text = cell.toString().trim();
        if (text) {
          const detectedLang = detectLanguage(text);
          languageDetections[detectedLang] = (languageDetections[detectedLang] || 0) + 1;
          totalCells++;
        }
      });
    });
    
    if (totalCells === 0) {
      SpreadsheetApp.getUi().alert('Info', 'No text found in the selected range.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    // Find the most frequently matched language
    let mostCommonLang = 'auto';
    let maxCount = 0;

    Object.entries(languageDetections).forEach(([lang, count]) => {
      if (count > maxCount) {
        maxCount = count;
        mostCommonLang = lang;
      }
    });

    const languageNames = getLanguageNames();
    const languageName = languageNames[mostCommonLang] || 'Not recognized';

    // No confidence score is reported: this is a stopword match, not a
    // statistical detector, and inventing a percentage would misrepresent it.
    let message = 'Language Guess (keyword match)\n\n';
    message += `This check looks for common words in English, Spanish, French, German, Italian and Portuguese only. Cells in any other language are reported as "Not recognized".\n\n`;
    message += `Most matched: ${languageName} (${maxCount} of ${totalCells} cells)\n\n`;
    message += 'Breakdown:\n';

    Object.entries(languageDetections)
      .sort(([, a], [, b]) => b - a)
      .forEach(([lang, count]) => {
        const name = languageNames[lang] || 'Not recognized';
        message += `${name}: ${count} of ${totalCells} cells\n`;
      });

    message += '\nWhen translating, leave the source language on "Auto" — Google Translate does its own detection, which is more reliable than this check.';

    SpreadsheetApp.getUi().alert('Language Guess', message, SpreadsheetApp.getUi().ButtonSet.OK);

  } catch (error) {
    console.error('Error in auto-detect language:', error);
    SpreadsheetApp.getUi().alert('Error', 'Language detection failed: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function getSupportedLanguages() {
  return {
    success: true,
    languages: {
      'auto': 'Auto-detect',
      'af': 'Afrikaans',
      'am': 'Amharic',
      'ar': 'Arabic',
      'az': 'Azerbaijani',
      'be': 'Belarusian',
      'bg': 'Bulgarian',
      'bn': 'Bengali',
      'ca': 'Catalan',
      'ceb': 'Cebuano',
      'cs': 'Czech',
      'cy': 'Welsh',
      'da': 'Danish',
      'de': 'German',
      'el': 'Greek',
      'en': 'English',
      'eo': 'Esperanto',
      'es': 'Spanish',
      'et': 'Estonian',
      'eu': 'Basque',
      'fa': 'Persian',
      'fi': 'Finnish',
      'fr': 'French',
      'ga': 'Irish',
      'gl': 'Galician',
      'gu': 'Gujarati',
      'ha': 'Hausa',
      'he': 'Hebrew',
      'hi': 'Hindi',
      'hr': 'Croatian',
      'hu': 'Hungarian',
      'hy': 'Armenian',
      'id': 'Indonesian',
      'ig': 'Igbo',
      'is': 'Icelandic',
      'it': 'Italian',
      'ja': 'Japanese',
      'jv': 'Javanese',
      'ka': 'Georgian',
      'kk': 'Kazakh',
      'km': 'Khmer',
      'kn': 'Kannada',
      'ko': 'Korean',
      'ku': 'Kurdish (Kurmanji)',
      'ky': 'Kyrgyz',
      'la': 'Latin',
      'lo': 'Lao',
      'lt': 'Lithuanian',
      'lv': 'Latvian',
      'mg': 'Malagasy',
      'mk': 'Macedonian',
      'ml': 'Malayalam',
      'mn': 'Mongolian',
      'mr': 'Marathi',
      'ms': 'Malay',
      'mt': 'Maltese',
      'my': 'Burmese',
      'ne': 'Nepali',
      'nl': 'Dutch',
      'no': 'Norwegian',
      'ny': 'Chichewa',
      'pa': 'Punjabi',
      'pl': 'Polish',
      'ps': 'Pashto',
      'pt': 'Portuguese',
      'ro': 'Romanian',
      'ru': 'Russian',
      'rw': 'Kinyarwanda',
      'sd': 'Sindhi',
      'si': 'Sinhala',
      'sk': 'Slovak',
      'sl': 'Slovenian',
      'sn': 'Shona',
      'so': 'Somali',
      'sq': 'Albanian',
      'sr': 'Serbian',
      'st': 'Sesotho',
      'su': 'Sundanese',
      'sv': 'Swedish',
      'sw': 'Swahili',
      'ta': 'Tamil',
      'te': 'Telugu',
      'tg': 'Tajik',
      'th': 'Thai',
      'tl': 'Filipino',
      'tr': 'Turkish',
      'uk': 'Ukrainian',
      'ur': 'Urdu',
      'uz': 'Uzbek',
      'vi': 'Vietnamese',
      'xh': 'Xhosa',
      'yi': 'Yiddish',
      'yo': 'Yoruba',
      'zh': 'Chinese (Simplified)',
      'zh-TW': 'Chinese (Traditional)',
      'zu': 'Zulu'
    }
  };
}

function getLanguageNames() {
  const languages = getSupportedLanguages();
  return languages.languages;
}

function batchTranslate(batchData) {
  try {
    const results = [];
    const batchSize = parseInt(getSettingValue('batch_size', '50'));
    
    for (let i = 0; i < batchData.length; i += batchSize) {
      const batch = batchData.slice(i, i + batchSize);
      
      batch.forEach((item, index) => {
        try {
          const result = translateText(item.text, item.sourceLanguage, item.targetLanguage);
          results.push({
            index: i + index,
            ...result
          });
        } catch (error) {
          results.push({
            index: i + index,
            success: false,
            message: error.message,
            originalText: item.text
          });
        }
      });
      
      // Add delay between batches
      if (i + batchSize < batchData.length) {
        Utilities.sleep(200);
      }
    }
    
    return {
      success: true,
      results: results,
      totalProcessed: results.length,
      successCount: results.filter(r => r.success).length
    };
    
  } catch (error) {
    console.error('Error in batch translate:', error);
    return { success: false, message: 'Batch translation failed: ' + error.message };
  }
}

function saveTranslationHistory(translations) {
  try {
    if (!Array.isArray(translations) || translations.length === 0) {
      return;
    }
    
    const historySheet = getOrCreateSheet(HISTORY_SHEET_NAME);
    
    const rows = translations.map(t => [
      t.timestamp,
      t.sourceLanguage,
      t.targetLanguage,
      t.originalText,
      t.translatedText,
      t.sourceRange,
      t.targetRange,
      t.user,
      t.confidence
    ]);
    
    historySheet.getRange(historySheet.getLastRow() + 1, 1, rows.length, 9).setValues(rows);
    
  } catch (error) {
    console.error('Error saving translation history:', error);
  }
}

function getTranslationHistory(limit) {
  try {
    limit = limit || 100;
    
    const historySheet = getOrCreateSheet(HISTORY_SHEET_NAME);
    const data = historySheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, history: [] };
    }
    
    const headers = data[0];
    const history = data.slice(1, limit + 1).map(row => {
      const entry = {};
      headers.forEach((header, index) => {
        entry[header.toLowerCase().replace(/\s+/g, '')] = row[index];
      });
      return entry;
    });
    
    // Sort by timestamp descending
    history.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
    
    return { success: true, history: history };
    
  } catch (error) {
    console.error('Error getting translation history:', error);
    return { success: false, message: 'Failed to get translation history: ' + error.message };
  }
}

function viewTranslationHistory() {
  try {
    const historySheet = getOrCreateSheet(HISTORY_SHEET_NAME);
    historySheet.showSheet();
    SpreadsheetApp.setActiveSheet(historySheet);
    
  } catch (error) {
    console.error('Error viewing translation history:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to open translation history: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function clearTranslationHistory() {
  try {
    const ui = SpreadsheetApp.getUi();
    const result = ui.alert('Clear Translation History', 
      'Are you sure you want to clear all translation history? This action cannot be undone.', 
      ui.ButtonSet.YES_NO);
    
    if (result === ui.Button.YES) {
      const historySheet = getOrCreateSheet(HISTORY_SHEET_NAME);
      
      if (historySheet.getLastRow() > 1) {
        historySheet.getRange(2, 1, historySheet.getLastRow() - 1, historySheet.getLastColumn()).clear();
      }
      
      ui.alert('Success', 'Translation history cleared successfully.', ui.ButtonSet.OK);
    }
    
  } catch (error) {
    console.error('Error clearing translation history:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to clear history: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function getCurrentSelection() {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    
    if (!range) {
      return { success: false, message: 'No range selected.' };
    }
    
    const values = range.getValues();
    let textCellCount = 0;
    let totalCellCount = range.getNumRows() * range.getNumColumns();
    
    // Count cells with text content
    values.forEach(row => {
      row.forEach(cell => {
        if (cell && cell.toString().trim()) {
          textCellCount++;
        }
      });
    });
    
    return {
      success: true,
      sheetName: sheet.getName(),
      range: range.getA1Notation(),
      numRows: range.getNumRows(),
      numCols: range.getNumColumns(),
      totalCells: totalCellCount,
      textCells: textCellCount,
      sampleText: textCellCount > 0 ? values.flat().find(cell => cell && cell.toString().trim())?.toString().substring(0, 100) : ''
    };
    
  } catch (error) {
    console.error('Error getting current selection:', error);
    return { success: false, message: 'Failed to get current selection: ' + error.message };
  }
}

function initializeSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const defaultSettings = {
    'TF_DEFAULT_SOURCE_LANGUAGE': 'auto',
    'TF_DEFAULT_TARGET_LANGUAGE': 'en',
    'TF_OUTPUT_MODE': 'new_column',
    'TF_PRESERVE_FORMATTING': 'true',
    'TF_BATCH_SIZE': '50',
    'TF_ENABLE_HISTORY': 'true',
    'TF_USE_GLOSSARY': 'true',
    'TF_USE_MEMORY': 'true'
  };

  Object.entries(defaultSettings).forEach(([key, value]) => {
    if (!properties.getProperty(key)) {
      properties.setProperty(key, value);
    }
  });
}

function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  return {
    defaultSourceLanguage: properties.getProperty('TF_DEFAULT_SOURCE_LANGUAGE') || 'auto',
    defaultTargetLanguage: properties.getProperty('TF_DEFAULT_TARGET_LANGUAGE') || 'en',
    outputMode: properties.getProperty('TF_OUTPUT_MODE') || 'new_column',
    preserveFormatting: properties.getProperty('TF_PRESERVE_FORMATTING') === 'true',
    batchSize: parseInt(properties.getProperty('TF_BATCH_SIZE')) || 50,
    enableHistory: properties.getProperty('TF_ENABLE_HISTORY') === 'true',
    // Both default to on for a document that has never been configured.
    useGlossary: properties.getProperty('TF_USE_GLOSSARY') !== 'false',
    useMemory: properties.getProperty('TF_USE_MEMORY') !== 'false'
  };
}

function saveSettings(settings) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    
    properties.setProperties({
      'TF_DEFAULT_SOURCE_LANGUAGE': settings.defaultSourceLanguage || 'auto',
      'TF_DEFAULT_TARGET_LANGUAGE': settings.defaultTargetLanguage || 'en',
      'TF_OUTPUT_MODE': settings.outputMode || 'new_column',
      'TF_PRESERVE_FORMATTING': settings.preserveFormatting ? 'true' : 'false',
      'TF_BATCH_SIZE': (settings.batchSize || 50).toString(),
      'TF_ENABLE_HISTORY': settings.enableHistory ? 'true' : 'false',
      'TF_USE_GLOSSARY': settings.useGlossary === false ? 'false' : 'true',
      'TF_USE_MEMORY': settings.useMemory === false ? 'false' : 'true'
    });
    
    return { success: true, message: 'Settings saved successfully!' };
    
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, message: 'Failed to save settings: ' + error.message };
  }
}

function getSettingValue(key, defaultValue) {
  try {
    // Document properties (saved via the Settings dialog) take precedence
    const propValue = PropertiesService.getDocumentProperties().getProperty('TF_' + key.toUpperCase());
    if (propValue !== null && propValue !== '') {
      return propValue;
    }

    const settingsSheet = getOrCreateSheet(SETTINGS_SHEET_NAME);
    const data = settingsSheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === key) {
        return data[i][1] || defaultValue;
      }
    }
    
    return defaultValue;
    
  } catch (error) {
    return defaultValue;
  }
}

function getOrCreateSheet(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }
  
  return sheet;
}

/**
 * Custom function for direct cell translation
 * Usage: =TRANSLATE_SHEET(A1, "es") or =TRANSLATE_SHEET(A1, "auto", "fr")
 */
function TRANSLATE_SHEET(text, targetLanguage, sourceLanguage) {
  try {
    if (!text || text.toString().trim() === '') {
      return '';
    }
    
    const source = sourceLanguage || 'auto';
    const target = targetLanguage || 'en';
    
    return LanguageApp.translate(text.toString(), source === 'auto' ? '' : source, target);
    
  } catch (error) {
    return `#ERROR: ${error.message}`;
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}