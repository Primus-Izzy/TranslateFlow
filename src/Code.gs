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
    .addItem('Auto-Detect Language', 'autoDetectLanguage')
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
        ['enable_history', 'true', 'Save translation history'],
        ['auto_detect_confidence', '0.8', 'Confidence threshold for auto language detection']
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
    
    const translatedValues = [];
    const translationHistory = [];
    let translatedCount = 0;
    
    // Process in batches to avoid timeout
    const batchSize = parseInt(getSettingValue('batch_size', '50'));
    
    for (let i = 0; i < values.length; i++) {
      const translatedRow = [];
      
      for (let j = 0; j < values[i].length; j++) {
        const originalText = values[i][j].toString();
        
        if (originalText.trim() === '') {
          translatedRow.push(originalText);
          continue;
        }
        
        try {
          // Detect source language if auto
          let sourceLanguage = translationData.sourceLanguage;
          if (sourceLanguage === 'auto') {
            sourceLanguage = detectLanguage(originalText);
          }
          
          // Skip translation if source and target are the same
          if (sourceLanguage === translationData.targetLanguage) {
            translatedRow.push(originalText);
            continue;
          }
          
          // Translate the text
          const translatedText = LanguageApp.translate(
            originalText,
            sourceLanguage === 'auto' ? '' : sourceLanguage,
            translationData.targetLanguage
          );
          
          translatedRow.push(translatedText);
          translatedCount++;
          
          // Record translation history
          if (getSettingValue('enable_history', 'true') === 'true') {
            translationHistory.push({
              timestamp: new Date(),
              sourceLanguage: sourceLanguage,
              targetLanguage: translationData.targetLanguage,
              originalText: originalText,
              translatedText: translatedText,
              sourceRange: `${translationData.sourceRange}`,
              targetRange: '', // Will be updated after determining output location
              user: Session.getActiveUser().getEmail(),
              confidence: 1.0 // LanguageApp doesn't provide confidence scores
            });
          }
          
        } catch (translateError) {
          console.error('Error translating cell:', translateError);
          translatedRow.push(`[Translation Error: ${originalText}]`);
        }
        
        // Add small delay for large batches to avoid quota issues
        if (translatedCount % batchSize === 0) {
          Utilities.sleep(100);
        }
      }
      
      translatedValues.push(translatedRow);
    }
    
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
      message: `Successfully translated ${translatedCount} cells.`,
      translatedCount: translatedCount,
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

function detectLanguage(text) {
  try {
    if (!text || text.trim() === '') {
      return 'auto';
    }
    
    // Use a simple heuristic approach since LanguageApp doesn't have detect
    // Check for common patterns to guess language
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
    
    // Find most common language
    let mostCommonLang = 'auto';
    let maxCount = 0;
    
    Object.entries(languageDetections).forEach(([lang, count]) => {
      if (count > maxCount) {
        maxCount = count;
        mostCommonLang = lang;
      }
    });
    
    const percentage = Math.round((maxCount / totalCells) * 100);
    const languageNames = getLanguageNames();
    const languageName = languageNames[mostCommonLang] || mostCommonLang.toUpperCase();
    
    let message = `Language Detection Results:\n\n`;
    message += `Most likely language: ${languageName} (${percentage}% confidence)\n`;
    message += `Analyzed ${totalCells} cells\n\n`;
    message += `Distribution:\n`;
    
    Object.entries(languageDetections)
      .sort(([,a], [,b]) => b - a)
      .forEach(([lang, count]) => {
        const name = languageNames[lang] || lang.toUpperCase();
        const pct = Math.round((count / totalCells) * 100);
        message += `${name}: ${count} cells (${pct}%)\n`;
      });
    
    SpreadsheetApp.getUi().alert('Language Detection', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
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
      'ar': 'Arabic',
      'be': 'Belarusian',
      'bg': 'Bulgarian',
      'ca': 'Catalan',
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
      'he': 'Hebrew',
      'hi': 'Hindi',
      'hr': 'Croatian',
      'hu': 'Hungarian',
      'id': 'Indonesian',
      'is': 'Icelandic',
      'it': 'Italian',
      'ja': 'Japanese',
      'ko': 'Korean',
      'la': 'Latin',
      'lt': 'Lithuanian',
      'lv': 'Latvian',
      'mk': 'Macedonian',
      'ms': 'Malay',
      'mt': 'Maltese',
      'nl': 'Dutch',
      'no': 'Norwegian',
      'pl': 'Polish',
      'pt': 'Portuguese',
      'ro': 'Romanian',
      'ru': 'Russian',
      'sk': 'Slovak',
      'sl': 'Slovenian',
      'sq': 'Albanian',
      'sr': 'Serbian',
      'sv': 'Swedish',
      'sw': 'Swahili',
      'th': 'Thai',
      'tl': 'Filipino',
      'tr': 'Turkish',
      'uk': 'Ukrainian',
      'vi': 'Vietnamese',
      'yi': 'Yiddish',
      'zh': 'Chinese (Simplified)',
      'zh-TW': 'Chinese (Traditional)'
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
    'TF_AUTO_DETECT_CONFIDENCE': '0.8'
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
    autoDetectConfidence: parseFloat(properties.getProperty('TF_AUTO_DETECT_CONFIDENCE')) || 0.8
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
      'TF_AUTO_DETECT_CONFIDENCE': (settings.autoDetectConfidence || 0.8).toString()
    });
    
    return { success: true, message: 'Settings saved successfully!' };
    
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, message: 'Failed to save settings: ' + error.message };
  }
}

function getSettingValue(key, defaultValue) {
  try {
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