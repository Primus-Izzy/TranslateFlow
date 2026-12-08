// Unit tests for TranslateFlow, run against the gas-mock Apps Script runtime. LanguageApp.translate
// is replaced by a fake translator that understands TranslateFlow's batch delimiter, so results,
// call counts and Google's error messages (rate limits, the daily quota) can be checked.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const DELIMITER = '\n@@@\n';
const midnightNY = (y, m, d) => new Date(Date.UTC(y, m - 1, d, 5));
const plain = value => JSON.parse(JSON.stringify(value));
const isDate = value => Object.prototype.toString.call(value) === '[object Date]';

/** A product list with words, formulas, numbers, dates, an email, a link and a code. */
const PRODUCTS = () => [
  ['Product', 'Description', 'Price', 'Added', 'Contact'],
  ['Mug', 'A big red mug', 12.5, midnightNY(2024, 1, 15), 'sales@example.com'],
  ['Pen', '=A3&" set"', 3, midnightNY(2024, 2, 1), 'https://example.com/pen'],
  ['', '', '', '', ''],
  ['Lamp', 'A big red mug', 40, midnightNY(2024, 3, 9), "'00123"],
  ['Mug', "It's great", 7, true, 'Ships today'],
];

/** Translates each delimiter-separated segment, like Google Translate does with the batch. */
const segments = fn => (text, from, to) => text.split(DELIMITER).map(part => fn(part, from, to)).join(DELIMITER);
const fakeTranslate = segments((text, from, to) => `${to.toUpperCase()}: ${text}`);

function shop(options = {}) {
  const { sheets = {}, translate = fakeTranslate, ...rest } = options;
  return createAddonRuntime(SRC, { spreadsheet: { name: 'Shop', sheets: { Products: PRODUCTS(), ...sheets } }, translate, ...rest });
}

const column = (rt, sheet, index) => rt.values(sheet).map(row => row[index]);
const calls = rt => rt.state.translations.map(t => [t.text, t.source, t.target]);
const historyRows = rt => (rt.sheetNames().includes('TranslateFlow History') ? rt.values('TranslateFlow History') : []);
const memoryRows = rt => (rt.sheetNames().includes('TranslateFlow Memory') ? rt.values('TranslateFlow Memory').slice(1) : []);
const active = rt => rt.eval('SpreadsheetApp.getActiveSheet().getName()');

/** Makes every LanguageApp call look like it took `ms` milliseconds to the add-on's clock. */
function slowClock(rt, ms) {
  rt.eval('(() => { const real = Date.now; globalThis.__offset = 0; Date.now = () => real() + globalThis.__offset; })()');
  return (text, from, to) => {
    rt.context.__offset += ms;
    return fakeTranslate(text, from, to);
  };
}

test('the menu works before authorization, every item has a handler, and the dialogs open without creating sheets', () => {
  const rt = shop();
  const items = rt.open('NONE');
  assert.deepEqual(items.map(item => item.caption), [
    'Open TranslateFlow', 'Quick Translate Selection', 'Detect Language of Selection', 'Translation History', 'Settings', 'Help',
  ]);
  for (const item of items) assert.ok(rt.hasFunction(item.functionName), `${item.functionName} exists`);
  const fresh = shop();
  fresh.call('onInstall', fresh.installEvent());
  assert.equal(fresh.menuItems().length, 6);
  fresh.call('openSidebar');
  fresh.call('openSettings');
  fresh.call('openHelp');
  assert.deepEqual(fresh.state.ui.map(ui => [ui.type, ui.title]), [
    ['sidebar', 'TranslateFlow - Translation Tool'], ['sidebar', 'TranslateFlow Settings'], ['modal', 'TranslateFlow Help'],
  ]);
  assert.ok(fresh.state.ui.every(ui => !ui.html.includes('<?')));
  assert.match(fresh.state.ui[2].html, /TranslateFlow 1\.1\.0/);
  assert.doesNotMatch(fresh.state.ui[1].html, /batch-size/, 'the Batch Size setting that did nothing is gone');
  assert.deepEqual(fresh.sheetNames(), ['Products'], 'opening the add-on creates no sheets');
});

test('sidebar data is plain data: accurate selection counts, 133 languages, glossary and memory, and no sheet is created', () => {
  const rt = shop();
  rt.select('Products!A1:E1000');
  const data = rt.callFromClient('getSidebarData');
  assert.notEqual(data, null);
  assert.deepEqual(rt.state.clientProblems, []);
  assert.deepEqual(data.selection, {
    success: true, sheetName: 'Products', range: 'A1:E1000', totalCells: 5000, textCells: 13, formulaCells: 1, otherCells: 11,
    sampleText: 'Product', ownSheet: false,
  });
  assert.equal(data.sourceLanguage, 'auto');
  assert.equal(data.targetLanguage, 'en');
  const codes = Object.keys(data.languages);
  assert.equal(codes[0], 'auto', 'Auto-detect is listed first (the sidebar offers it as a source only)');
  assert.equal(codes.length, 134);
  for (const code of ['yo', 'ig', 'ha', 'sw', 'zu', 'zh-CN', 'zh-TW', 'he']) assert.ok(codes.includes(code), code);
  const names = codes.slice(1).map(code => data.languages[code]);
  assert.deepEqual(names, [...names].sort((a, b) => a.localeCompare(b)), 'sorted by name');
  assert.deepEqual(data.glossary, { success: true, terms: [], maxTerms: 200 });
  assert.deepEqual(data.memory, { success: true, entries: 0, pairs: [] });
  assert.deepEqual(rt.sheetNames(), ['Products'], 'reading the memory statistics does not create the memory sheet');
});

test('new columns are inserted next to the selection; only words are translated, in one batched call', () => {
  const rt = shop();
  rt.eval("SpreadsheetApp.getActive().getRange('Products!B1:B6').setNumberFormat('@').setBackground('#fff2cc'); SpreadsheetApp.getActive().getSheetByName('Products').setColumnWidth(2, 240)");
  rt.select('Products!A1:B6');
  const result = rt.callFromClient('translateSelection', { sourceLanguage: 'auto', targetLanguage: 'es', outputMode: 'new_column', preserveFormatting: true });
  assert.equal(result.done, true);
  assert.equal(result.message, 'Translated 9 cells to Spanish into new columns C:D. Left as they are: 1 formula.');
  const values = rt.values('Products');
  assert.deepEqual(values[0], ['Product', 'Description', 'ES: Product', 'ES: Description', 'Price', 'Added', 'Contact'], 'existing columns move right, nothing is overwritten');
  assert.deepEqual(column(rt, 'Products', 3), ['ES: Description', 'ES: A big red mug', 'Pen set', '', 'ES: A big red mug', "ES: It's great"]);
  assert.deepEqual(column(rt, 'Products', 4), ['Price', 12.5, 3, '', 40, 7]);
  assert.ok(isDate(values[1][5]), 'dates stay dates');
  assert.deepEqual(rt.formulas('Products').map(f => f.formula), ['=A3&" set"'], 'the formula is untouched (its value is copied)');
  assert.equal(rt.state.translations.length, 1, 'all texts go to Google Translate in one request');
  assert.equal(calls(rt)[0][0].split(DELIMITER).length, 7, 'repeated texts are sent once');
  assert.equal(calls(rt)[0][1], '', 'auto-detect lets Google Translate recognize the language');
  const formats = plain(rt.eval("SpreadsheetApp.getActive().getRange('Products!D1:D2').getBackgrounds()"));
  assert.deepEqual(formats, [['#fff2cc'], ['#fff2cc']], 'formatting is copied');
  assert.equal(rt.eval("SpreadsheetApp.getActive().getSheetByName('Products').getColumnWidth(4)"), 240);
  assert.equal(rt.eval("SpreadsheetApp.getActive().getRange('Products!D1').getNote()"), 'TranslateFlow: Spanish translation of column B.');
  assert.equal(active(rt), 'Products', 'the hidden history and memory sheets do not take the user away from their sheet');
  assert.equal(rt.eval("SpreadsheetApp.getActive().getSheetByName('TranslateFlow Memory').isSheetHidden()"), true);
});

test('in place, only text with words changes; formulas, numbers, dates, emails, links and codes stay', () => {
  const tricky = { 'Ships today': '=SUM(1,2)', Lamp: '- 00123', Mug: '12%' };
  const rt = shop({ translate: segments((text, from, to) => tricky[text] || `${to.toUpperCase()}: ${text}`) });
  rt.select('Products!A1:E6');
  const result = rt.callFromClient('translateSelection', { sourceLanguage: 'en', targetLanguage: 'fr', outputMode: 'replace' });
  assert.match(result.message, /^Translated 13 cells from English to French in place\. Left as they are: 1 formula, 8 numbers or dates, 3 cells without words \(codes, emails, links\)\.$/);
  const values = rt.values('Products');
  assert.deepEqual(values[1], ['12%', 'FR: A big red mug', 12.5, values[1][3], 'sales@example.com']);
  assert.ok(isDate(values[1][3]) && values[1][3].getTime() === midnightNY(2024, 1, 15).getTime(), 'dates keep their value');
  assert.deepEqual(values[2].slice(0, 3), ['FR: Pen', 'FR: Pen set', 3]);
  assert.deepEqual(values[4], ['- 00123', 'FR: A big red mug', 40, values[4][3], '00123']);
  assert.deepEqual(values[5].slice(3), [true, '=SUM(1,2)']);
  assert.deepEqual(rt.formulas('Products').map(f => f.formula), ['=A3&" set"'], 'a translation that looks like a formula is stored as text');
  assert.ok(calls(rt).every(c => c[1] === 'en'));
  assert.ok(!calls(rt).some(c => /12\.5|2024|true|example\.com|00123/.test(c[0])), 'numbers, dates, booleans, emails, links and codes are never sent to Google');
});

test('a batch whose delimiters come back mangled is translated cell by cell, keeping every cell aligned', () => {
  const rt = shop({ translate: (text, from, to) => (text.includes(DELIMITER) ? text.replace(/@@@/g, '§') : `${to}: ${text}`) });
  rt.select('Products!A2:A6');
  const result = rt.callFromClient('translateSelection', { targetLanguage: 'de', outputMode: 'replace' });
  assert.equal(result.message, 'Translated 4 cells to German in place.');
  assert.deepEqual(column(rt, 'Products', 0).slice(1), ['de: Mug', 'de: Pen', '', 'de: Lamp', 'de: Mug']);
  assert.equal(rt.state.translations.length, 1 + 3, 'one batch attempt, then one call per distinct text');
});

test('a new sheet never replaces an existing one, keeps cell addresses and copies formulas', () => {
  const rt = shop({ sheets: { 'Products (DE)': [['my own notes']] } });
  rt.eval("SpreadsheetApp.getActive().getSheetByName('Products').setFrozenRows(1)");
  rt.select('Products!A2:B6');
  const result = rt.callFromClient('translateSelection', { targetLanguage: 'de', outputMode: 'new_sheet' });
  assert.equal(result.message, 'Translated 7 cells to German into the new sheet "Products (DE) 2". Left as they are: 1 formula.');
  assert.deepEqual(rt.values('Products (DE)'), [['my own notes']]);
  assert.deepEqual(rt.values('Products (DE) 2'), [
    ['', ''], ['DE: Mug', 'DE: A big red mug'], ['DE: Pen', 'DE: Pen set'], ['', ''], ['DE: Lamp', 'DE: A big red mug'], ['DE: Mug', "DE: It's great"],
  ]);
  assert.deepEqual(rt.formulas('Products (DE) 2').map(f => f.formula), ['=A3&" set"'], 'formulas are copied as formulas');
  assert.equal(active(rt), 'Products (DE) 2', 'the result is shown');
  assert.equal(rt.eval("SpreadsheetApp.getActive().getSheetByName('Products (DE) 2').getFrozenRows()"), 1);
  assert.deepEqual(rt.values('Products')[1].slice(0, 2), ['Mug', 'A big red mug'], 'the source is unchanged');
});

test('large selections are translated in chunks that continue until done, with one history row per translation', () => {
  // Paragraphs of about 2,300 characters: each fills a request to Google Translate on its own.
  const paragraph = i => `Paragraph ${i}. ${'Lorem ipsum dolor sit amet. '.repeat(80)}`;
  const rows = [['Phrase'], ...Array.from({ length: 12 }, (_, i) => [paragraph(i + 1)])];
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'S', sheets: { Data: rows } }, translate: (...args) => tick(...args) });
  const tick = slowClock(rt, 9000);
  rt.select('Data!A1:A13');
  let result = rt.callFromClient('translateSelection', { targetLanguage: 'it', outputMode: 'replace', useMemory: false });
  const progress = [];
  while (!result.done) {
    progress.push(`${result.translatedCount}/${result.totalCells}`);
    const cells = rt.values('Data').map(row => row[0]);
    assert.ok(cells[result.translatedCount - 1].startsWith(`IT: Paragraph ${result.translatedCount - 1}.`), 'finished cells are written after each chunk');
    assert.ok(cells[result.translatedCount].startsWith(`Paragraph ${result.translatedCount}.`), 'the rest waits for the next chunk');
    result = rt.callFromClient('continueTranslation', result.job);
  }
  assert.deepEqual(progress, ['4/13', '7/13', '10/13'], 'the short header shares the first request; then three paragraphs per chunk');
  assert.equal(result.message, 'Translated 13 cells to Italian in place.');
  assert.ok(rt.values('Data')[12][0].startsWith('IT: Paragraph 12.'));
  assert.equal(historyRows(rt).length, 2, 'one history row per translation, not per chunk');
  assert.deepEqual(rt.callFromClient('continueTranslation', { version: 2, sheetId: 'x' }), { success: false, message: 'This translation can no longer be continued. Start it again.' });
  assert.match(rt.callFromClient('continueTranslation', { ...result.job, stopped: 'daily' }).message, /already stopped/);
});

test('more than 2,000 cells with text are refused up front and nothing changes', () => {
  const rows = [['Phrase'], ...Array.from({ length: 2001 }, (_, i) => [`Line ${i}`])];
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'S', sheets: { Data: rows } }, translate: fakeTranslate });
  rt.select('Data!A2:A2002');
  const result = rt.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'new_column' });
  assert.deepEqual(result, {
    success: false,
    message: 'That range holds 2001 cells with text. TranslateFlow translates at most 2000 cells per run to stay inside the Google Translate quota. Select a smaller range and run it again.',
  });
  assert.equal(rt.values('Data')[0].length, 1, 'no column was inserted');
  assert.equal(rt.state.translations.length, 0);
});

test('rate limits are retried, the daily quota stops cleanly, and a failed cell keeps its text', () => {
  let count = 0;
  const busyOnce = shop({ translate: (text, from, to) => {
    count++;
    if (count === 1) throw new Error('Service invoked too many times in a short time: translate. Try Utilities.sleep(1000) between calls.');
    return fakeTranslate(text, from, to);
  } });
  busyOnce.select('Products!B2:B6');
  assert.equal(busyOnce.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'replace' }).message, 'Translated 3 cells to Spanish in place. Left as they are: 1 formula.');
  assert.deepEqual(busyOnce.state.sleeps, [1000]);

  const alwaysBusy = shop({ translate: () => {
    throw new Error('Service invoked too many times in a short time: translate.');
  } });
  alwaysBusy.select('Products!B2:B2');
  const paused = alwaysBusy.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'replace' });
  assert.equal(paused.done, false);
  assert.equal(paused.retryAfterMs, 5000, 'the sidebar waits and continues');

  let used = 0;
  const items = [['Item'], ...Array.from({ length: 45 }, (_, i) => [`Item number ${i + 1}`])];
  const quota = createAddonRuntime(SRC, { spreadsheet: { name: 'S', sheets: { Data: items } }, translate: (text, from, to) => {
    if (++used > 1) throw new Error('Service invoked too many times for one day: translate.');
    return fakeTranslate(text, from, to);
  } });
  quota.select('Data!A2:A46');
  const stopped = quota.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'replace' });
  assert.equal(stopped.done, true);
  assert.match(stopped.message, /^Google's daily translation limit for your account was reached after 40 of 45 cells\. The rest were left untranslated; run the translation again tomorrow\./);
  assert.deepEqual(column(quota, 'Data', 0).slice(40, 42), ['ES: Item number 40', 'Item number 41'], 'finished cells are kept; the rest keep their text');
  assert.ok(!JSON.stringify(quota.values('Data')).includes('Translation Error'), 'no error text is written into cells');
  assert.equal(quota.state.translations.length, 2, 'two batches of up to 40 cells; it stops instead of trying every remaining cell');
  assert.equal(historyRows(quota)[1][8], 'Stopped: daily translation limit reached');

  const flaky = shop({ translate: segments((text, from, to) => {
    if (text === 'Lamp') throw new Error('Unexpected error while translating');
    return `${to.toUpperCase()}: ${text}`;
  }) });
  flaky.select('Products!A1:A6');
  const partial = flaky.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'replace' });
  assert.equal(partial.message, 'Translated 4 cells to Spanish in place. 1 cell could not be translated and kept the original text (Unexpected error while translating).');
  assert.equal(flaky.values('Products')[4][0], 'Lamp', 'a failed cell keeps its text');
});

test('long text is split into pieces, surrounding spaces are kept and HTML entities decoded', () => {
  const rt = shop({ translate: segments((text, from, to) => `${to}: ${text}`.replace(/'/g, '&#39;')) });
  rt.select('Products!B1:B6');
  rt.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'new_column' });
  assert.equal(rt.values('Products')[5][2], "es: It's great", 'entities from Google Translate are decoded');

  const long = `${'Lorem ipsum dolor sit amet. '.repeat(250)}\n  Last line.  `;
  const pieces = createAddonRuntime(SRC, { spreadsheet: { name: 'S', sheets: { Data: [['  Intro &amp; more '], [long]] } }, translate: segments(text => `<${text.length}>`) });
  pieces.select('Data!A1:A2');
  pieces.callFromClient('translateSelection', { targetLanguage: 'de', outputMode: 'replace' });
  const lengths = pieces.state.translations.map(t => t.text.length);
  assert.ok(lengths.every(n => n <= 4500), `pieces of at most 4500 characters: ${lengths}`);
  assert.equal(pieces.values('Data')[0][0], '  <16> ', 'leading and trailing spaces are kept');
  assert.match(pieces.values('Data')[1][0], /^(<\d+>\s*)+$/);
});

test('glossary terms are never sent to Google and come back exactly as written in the cell', () => {
  const rt = shop({ sheets: { Copy: [['Acme Cloud keeps ACME data safe'], ['Try acme today'], ['Contains xg1gx already, Acme']] } });
  assert.deepEqual(rt.callFromClient('addGlossaryTerm', 'Acme'), { success: true, message: 'Glossary saved with 1 term(s).', terms: ['Acme'] });
  rt.callFromClient('addGlossaryTerm', 'Acme Cloud');
  assert.equal(rt.callFromClient('addGlossaryTerm', 'acme').message, '"acme" is already in the glossary.');
  assert.match(rt.callFromClient('addGlossaryTerm', 'x'.repeat(101)).message, /at most 100 characters long; this one has 101/);
  assert.equal(rt.callFromClient('addGlossaryTerm', '  ').message, 'Enter a term first.');
  rt.select('Copy!A1:A3');
  const result = rt.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'replace' });
  const sent = calls(rt)[0][0];
  assert.doesNotMatch(sent.split(DELIMITER).slice(0, 2).join(' '), /acme/i, 'the translator never sees the terms');
  assert.match(sent, /XG0GX keeps XG1GX data safe/, 'the longest term wins');
  assert.deepEqual(column(rt, 'Copy', 0), ['ES: Acme Cloud keeps ACME data safe', 'ES: Try acme today', 'ES: Contains xg1gx already, Acme']);
  assert.match(result.message, /Glossary terms were kept unchanged in 2 cells\. 1 cell already contained text shaped like a protection marker and was translated without glossary protection\./);

  const lossy = shop({ sheets: { Copy: [['Buy Acme now']] }, translate: segments(text => text.replace('XG0GX', 'XGOGX')) });
  lossy.callFromClient('saveGlossary', ['Acme']);
  lossy.select('Copy!A1');
  assert.match(lossy.callFromClient('translateSelection', { targetLanguage: 'fr', outputMode: 'replace' }).message, /1 cell came back without every protected term intact; check it\./);

  assert.deepEqual(rt.callFromClient('removeGlossaryTerm', 'ACME').terms, ['Acme Cloud']);
  assert.match(rt.callFromClient('saveGlossary', Array.from({ length: 201 }, (_, i) => `T${i}`)).message, /at most 200 terms; you supplied 201/);
  assert.match(rt.callFromClient('saveGlossary', Array.from({ length: 150 }, (_, i) => `${i} ${'w'.repeat(90)}`)).message, /too long to store/);
});

test('the translation memory reuses earlier translations, never undoes the glossary and stores text safely', () => {
  const rt = shop({ sheets: { Copy: [['=cmd text'], ['Hello'], ['Hello Acme']] } });
  rt.setValues('Copy', [["'=cmd text"], ['Hello'], ['Hello Acme']]);
  rt.select('Copy!A1:A3');
  rt.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'new_column' });
  assert.equal(rt.state.translations.length, 1);
  assert.deepEqual(memoryRows(rt).map(row => row.slice(0, 4)), [['auto', 'es', '=cmd text', 'ES: =cmd text'], ['auto', 'es', 'Hello', 'ES: Hello'], ['auto', 'es', 'Hello Acme', 'ES: Hello Acme']]);
  assert.deepEqual(rt.formulas('TranslateFlow Memory'), [], 'texts that look like formulas are stored as text');
  assert.deepEqual(rt.callFromClient('getTranslationMemoryStats'), { success: true, entries: 3, pairs: [{ pair: 'Auto-detect → Spanish', count: 3 }] });

  rt.callFromClient('addGlossaryTerm', 'Acme');
  rt.select('Copy!A1:A3');
  const again = rt.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'new_column' });
  assert.match(again.message, /^Translated 3 cells to Spanish into the new column B\. 2 came from translation memory and were not re-translated\. Glossary terms were kept unchanged in 1 cell\./);
  assert.equal(calls(rt)[1][0], 'Hello XG0GX', 'only the text holding a glossary term goes to Google again');

  rt.callFromClient('saveSettings', { useMemory: false });
  rt.select('Copy!A2');
  rt.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'new_column' });
  assert.equal(rt.state.translations.length, 3, 'with the memory off, Google is asked again');

  assert.deepEqual(rt.callFromClient('clearTranslationMemory'), { success: true, message: 'Translation memory cleared.' });
  assert.equal(rt.callFromClient('getTranslationMemoryStats').entries, 0);
  assert.equal(shop().callFromClient('clearTranslationMemory').message, 'The translation memory is already empty.');
});

test('invalid requests get clear messages and change nothing', () => {
  const rt = shop({ sheets: { Empty: [] } });
  const translate = (opts, a1 = 'Products!A1:B6') => {
    rt.select(a1);
    return rt.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'new_column', ...opts }).message;
  };
  assert.equal(translate({}, 'Products!C2:D3'), 'There is no text to translate in Products!C2:D3. Numbers, dates, formulas, email addresses and links are not translated.');
  assert.match(translate({ sourceLanguage: 'es' }), /already set to Spanish/);
  assert.match(translate({ targetLanguage: 'Klingon' }), /Unknown target language "Klingon"/);
  assert.match(translate({ targetLanguage: 'auto' }), /Unknown target language "auto"/);
  assert.match(translate({ outputMode: 'sideways' }), /Unknown output option "sideways"/);
  assert.match(translate({}, 'Products!H20:J30'), /The selected cells are empty/);
  assert.equal(rt.callFromClient('translateRange', { sheetName: 'Nope', sourceRange: 'A1' }).message, 'Sheet not found.');
  assert.match(rt.callFromClient('translateRange', { sheetName: 'Products', sourceRange: 'not a range' }).message, /is not a valid range on "Products"/);
  rt.callFromClient('translateText', 'Good morning', 'en', 'es');
  rt.eval("SpreadsheetApp.getActive().getSheetByName('TranslateFlow History').showSheet().activate()");
  assert.match(rt.callFromClient('translateSelection', { targetLanguage: 'es' }).message, /This is TranslateFlow's "TranslateFlow History" sheet/);
  assert.deepEqual(plain(rt.values('Products')), plain(PRODUCTS().map(row => row.map(v => (v === "'00123" ? '00123' : v === '=A3&" set"' ? 'Pen set' : v)))));
  assert.equal(rt.state.translations.length, 1);
});

test('Quick Translate asks for a language, accepts names, and follows the output setting', () => {
  const rt = shop({ uiResponses: { promptText: ['Japanese', 'Klingon', ''] } });
  rt.callFromClient('saveSettings', { outputMode: 'new_sheet', defaultTargetLanguage: 'pt' });
  rt.select('Products!A1:A6');
  rt.call('quickTranslateSelection');
  assert.match(rt.state.prompts[0].prompt, /^Translate 5 text cells in Products!A1:A6 into a new sheet\.\n\nType the language to translate into/);
  assert.match(rt.state.alerts[0].prompt, /^Translated 5 cells to Japanese into the new sheet "Products \(JA\)"\./);
  rt.select('Products!A1:A6');
  rt.call('quickTranslateSelection');
  assert.equal(rt.state.alerts[1].prompt, 'TranslateFlow does not know the language "Klingon". Type a name such as Spanish or a code such as es.');
  rt.select('Products!A1:A6');
  rt.call('quickTranslateSelection');
  assert.match(rt.state.prompts[2].prompt, /Leave it empty for Japanese\.$/, 'the last language used is the default');
  assert.match(rt.state.alerts[2].prompt, /to Japanese into the new sheet "Products \(JA\) 2"\. 5 came from translation memory/);

  const cancelled = shop({ uiResponses: { promptButton: 'CANCEL' } });
  cancelled.select('Products!A1:A6');
  cancelled.call('quickTranslateSelection');
  assert.deepEqual([cancelled.state.alerts.length, cancelled.state.translations.length, cancelled.sheetNames().length], [0, 0, 1]);

  const numbersOnly = shop();
  numbersOnly.select('Products!C2:C6');
  numbersOnly.call('quickTranslateSelection');
  assert.match(numbersOnly.state.alerts[0].prompt, /have no text to translate/);
});

test('language detection uses Google Sheets DETECTLANGUAGE through a temporary sheet that is removed again', () => {
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'S', sheets: { "Bob's list": [['Phrase'], ...Array.from({ length: 250 }, (_, i) => [`Hello ${i}`])], Other: [['x']] } } });
  rt.select("'Bob''s list'!A1:A251");
  const result = rt.callFromClient('detectSelectionLanguages');
  assert.deepEqual([result.checked, result.totalText, result.undetected], [200, 251, 200], 'up to 200 cells are checked');
  assert.equal(result.message, "Google Sheets could not detect the language of the text in Bob's list!A1:A251.");
  assert.deepEqual(rt.sheetNames(), ["Bob's list", 'Other'], 'the temporary sheet is deleted');
  assert.equal(active(rt), "Bob's list");
  rt.call('autoDetectLanguage');
  assert.equal(rt.state.alerts[0].title, 'Detect Language');
  rt.select("'Bob''s list'!C1:D2");
  assert.deepEqual(rt.callFromClient('detectSelectionLanguages'), { success: false, message: 'Select cells with text to detect their language.' });
});

test('text mode lets Google detect the language, applies the glossary and explains Google limits', () => {
  const rt = shop();
  rt.callFromClient('addGlossaryTerm', 'Acme');
  const result = rt.callFromClient('translateText', 'a cat from Acme', 'auto', 'Portuguese');
  assert.deepEqual(result, {
    success: true, originalText: 'a cat from Acme', translatedText: 'PT: a cat from Acme', sourceLanguage: 'auto', targetLanguage: 'pt',
    sourceName: 'Auto-detect', targetName: 'Portuguese', glossaryTerms: 1, glossaryMissing: 0, skipped: false,
  });
  assert.deepEqual(calls(rt), [['a cat from XG0GX', '', 'pt']], 'no word-list guess: Google gets an empty source language');
  assert.deepEqual(historyRows(rt)[1].slice(1, 6), ['Text', 'Auto-detect', 'Portuguese', 1, 15]);
  assert.equal(rt.callFromClient('translateText', '  ', 'auto', 'es').message, 'No text to translate.');
  assert.match(rt.callFromClient('translateText', 'x'.repeat(20001), 'auto', 'es').message, /Translate up to 20000 characters at a time/);
  assert.equal(rt.callFromClient('translateText', 'Hola', 'es', 'Spanish').skipped, true);
  const daily = shop({ translate: () => {
    throw new Error('Service invoked too many times for one day: translate.');
  } });
  assert.match(daily.callFromClient('translateText', 'Hi', 'en', 'es').message, /daily translation limit for your account has been reached\. Try again tomorrow/);
  const busy = shop({ translate: () => {
    throw new Error('Service invoked too many times in a short time: translate.');
  } });
  assert.match(busy.callFromClient('translateText', 'Hi', 'en', 'es').message, /Google Translate is busy\. Try again in a minute/);
  assert.equal(busy.state.sleeps.length, 2, 'it backs off before giving up');
});

test('settings default to on, are validated, and saving one part never resets another', () => {
  const rt = shop();
  assert.deepEqual(rt.callFromClient('getSettings'), {
    defaultSourceLanguage: 'auto', defaultTargetLanguage: 'en', outputMode: 'new_column', preserveFormatting: true, enableHistory: true, useGlossary: true, useMemory: true,
  });
  assert.equal(rt.callFromClient('saveSettings', { defaultTargetLanguage: 'auto' }).message, 'Choose a valid default language to translate into.');
  assert.match(rt.callFromClient('saveSettings', { defaultSourceLanguage: 'en', defaultTargetLanguage: 'English' }).message, /must be different/);
  assert.match(rt.callFromClient('saveSettings', { outputMode: 'clipboard' }).message, /Choose where translations go/);
  rt.callFromClient('saveSettings', { useGlossary: false, useMemory: false });
  const saved = rt.callFromClient('saveSettings', { defaultSourceLanguage: 'zh', defaultTargetLanguage: 'iw', outputMode: 'replace', preserveFormatting: false, enableHistory: false });
  assert.deepEqual(saved.settings, {
    defaultSourceLanguage: 'zh-CN', defaultTargetLanguage: 'he', outputMode: 'replace', preserveFormatting: false, enableHistory: false, useGlossary: false, useMemory: false,
  }, 'the Settings sidebar does not switch the glossary and memory back on');
  rt.state.properties.document.set('TF_DEFAULT_TARGET_LANGUAGE', 'zh-TW');
  rt.select('Products!A2:A3');
  rt.callFromClient('translateSelection', {});
  assert.deepEqual(column(rt, 'Products', 0).slice(1, 3), ['ZH-TW: Mug', 'ZH-TW: Pen'], 'the default output and languages are used');
  assert.ok(calls(rt).every(c => c[1] === 'zh-CN'));
  assert.ok(!rt.sheetNames().includes('TranslateFlow History'), 'no history when it is turned off');
  assert.ok(!rt.sheetNames().includes('TranslateFlow Memory'), 'no memory when it is turned off');
});

test('history lists translations newest first as plain text and never writes into a sheet it does not own', () => {
  const rt = shop({ timeZone: 'Asia/Tokyo' });
  assert.deepEqual(rt.callFromClient('getTranslationHistory', 10), { success: true, history: [], enabled: true });
  assert.match(rt.callFromClient('openHistorySheet').message, /No translations have been recorded/);
  rt.call('viewTranslationHistory');
  assert.match(rt.state.alerts[0].prompt, /No translations have been recorded/);
  rt.callFromClient('translateText', 'One', 'en', 'es');
  rt.callFromClient('translateText', 'Two', 'en', 'fr');
  rt.callFromClient('translateText', 'Three', 'en', 'de');
  const history = rt.callFromClient('getTranslationHistory', 2);
  assert.deepEqual(rt.state.clientProblems, [], 'no Date reaches the sidebar');
  assert.deepEqual(history.history.map(entry => entry.to), ['German', 'French'], 'newest first, limited');
  const tokyoDay = new Intl.DateTimeFormat('en-US', { timeZone: 'Asia/Tokyo', month: 'short', day: 'numeric', year: 'numeric' }).format(new Date());
  assert.equal(history.history[0].time.slice(0, tokyoDay.length), tokyoDay, 'times in the spreadsheet time zone');
  assert.ok(!JSON.stringify(historyRows(rt)).includes('tester@example.com'), 'the user email is not recorded');
  assert.equal(rt.eval("SpreadsheetApp.getActive().getSheetByName('TranslateFlow History').isSheetHidden()"), true);
  rt.callFromClient('openHistorySheet');
  assert.equal(active(rt), 'TranslateFlow History');
  assert.equal(rt.callFromClient('clearTranslationHistory').message, 'Translation history cleared.');
  assert.deepEqual(historyRows(rt), [['Time', 'Type', 'From language', 'To language', 'Cells translated', 'Characters sent', 'Source', 'Output', 'Notes']]);

  const own = shop({ sheets: { 'TranslateFlow History': [['My diary'], ['Day 1']], 'TranslateFlow Memory': [['Shopping'], ['Milk']] } });
  own.select('Products!A2');
  own.callFromClient('translateSelection', { targetLanguage: 'es', outputMode: 'replace' });
  assert.deepEqual(own.values('TranslateFlow History'), [['My diary'], ['Day 1']], 'a user sheet with the same name is left alone');
  assert.deepEqual(own.values('TranslateFlow Memory'), [['Shopping'], ['Milk']]);
});

test('the TRANSLATE_SHEET formula translates cells and ranges and validates languages', () => {
  const rt = shop();
  assert.deepEqual(plain(rt.call('TRANSLATE_SHEET', [['Hello', 5], ['', 'World'], ['user@example.com', true]], 'es')),
    [['ES: Hello', 5], ['', 'ES: World'], ['user@example.com', true]]);
  assert.equal(rt.call('TRANSLATE_SHEET', 'Hi', 'French', 'en'), 'FR: Hi');
  assert.equal(rt.call('TRANSLATE_SHEET', 'Hola', 'es', 'es'), 'Hola', 'the same language returns the text');
  assert.throws(() => rt.call('TRANSLATE_SHEET', 'Hi', 'zz'), /Unknown target language "zz"/);
  assert.throws(() => rt.call('TRANSLATE_SHEET', 'Hi', 'es', 'elvish'), /Unknown source language "elvish"/);
});
