/**
 * TranslateFlow translation engine: translates the text cells of a range with Google Translate
 * (Apps Script's LanguageApp service) in time-limited chunks. Each chunk joins cells into as few
 * LanguageApp calls as possible (translateTexts_ in Code.gs), applies the glossary and the
 * translation memory, and writes the finished cells. The sidebar keeps calling
 * continueTranslation() until the job is done, so a large selection shows real progress, can be
 * stopped, and never loses finished work to Apps Script's time limit.
 */

const CHUNK_TIME_MS = 25000;
const MENU_TIME_MS = 240000;
const MAX_PIECE_LENGTH = 4500;
const JOB_VERSION = 2;
const OUTPUT_MODES = {
  new_column: 'into new columns',
  replace: 'in place',
  new_sheet: 'into a new sheet'
};

/** Text Google Sheets would turn into a number, date, boolean or formula when written. */
const TEXT_MARKER_PATTERNS = [
  /^\s*[=+\-@']/,
  /^[(\s]*[+-]?\s*[$€£¥₹₦]?\s*[\d.,\s]*\d[\d.,\s]*%?\s*\)?\s*[$€£¥₹₦]?$/,
  /^[+-]?\d+(?:\.\d+)?e[+-]?\d+$/i,
  /^\d{1,4}[\/.\-]\d{1,2}(?:[\/.\-]\d{1,4})?(?:[ T]+\d{1,2}:\d{2}(?::\d{2})?\s*(?:[ap]\.?m\.?)?)?$/i,
  /^\d{1,2}:\d{2}(?::\d{2})?\s*(?:[ap]\.?m\.?)?$/i,
  /^(?:true|false)$/i
];

/** Validates the request, counts the work and prepares where the translations go. */
function createJob_(sheet, range, options, type) {
  if (!range) throw userError_('Select the cells you want to translate.');
  if (isOwnSheet_(sheet)) throw userError_('This is TranslateFlow\'s "' + sheet.getName() + '" sheet. Switch to the sheet you want to translate.');
  const settings = getSettings();
  const sourceInput = options.sourceLanguage === undefined || options.sourceLanguage === null || options.sourceLanguage === '' ? settings.defaultSourceLanguage : options.sourceLanguage;
  const source = normalizeLanguage_(sourceInput, true);
  if (!source) throw userError_('Unknown source language "' + truncate_(String(sourceInput), 30) + '".');
  const targetInput = options.targetLanguage || settings.defaultTargetLanguage;
  const target = normalizeLanguage_(targetInput, false);
  if (!target) throw userError_('Unknown target language "' + truncate_(String(targetInput), 30) + '". Choose a language to translate into.');
  if (source === target) throw userError_('The text is already set to ' + languageName_(target) + '. Choose a different language to translate into.');
  const mode = options.outputMode ? String(options.outputMode) : settings.outputMode;
  if (!Object.prototype.hasOwnProperty.call(OUTPUT_MODES, mode)) throw userError_('Unknown output option "' + truncate_(mode, 30) + '".');
  const preserve = typeof options.preserveFormatting === 'boolean' ? options.preserveFormatting : settings.preserveFormatting;

  const block = dataPart_(sheet, range);
  if (!block) throw userError_('The selected cells are empty. Select cells with text on "' + sheet.getName() + '".');
  const values = block.getValues();
  const formulas = block.getFormulas();
  const counts = countKinds_(values, formulas);
  if (!counts.text) {
    throw userError_('There is no text to translate in ' + sheet.getName() + '!' + block.getA1Notation() +
      '. Numbers, dates, formulas, email addresses and links are not translated.');
  }
  if (counts.text > TF_MAX_CELLS) {
    throw userError_(`That range holds ${counts.text} cells with text. TranslateFlow translates at most ${TF_MAX_CELLS} cells per run to stay inside the Google Translate quota. Select a smaller range and run it again.`);
  }
  const job = {
    version: JOB_VERSION,
    type: type,
    sheetId: sheet.getSheetId(),
    sheetName: sheet.getName(),
    row: block.getRow(),
    col: block.getColumn(),
    numRows: block.getNumRows(),
    numCols: block.getNumColumns(),
    source: source,
    target: target,
    mode: mode,
    preserve: preserve,
    glossary: options.useGlossary === undefined ? settings.useGlossary : options.useGlossary !== false,
    memory: options.useMemory === undefined ? settings.useMemory : options.useMemory !== false,
    total: counts.text,
    position: 0,
    next: 0,
    translated: 0,
    failed: 0,
    characters: 0,
    memoryHits: 0,
    glossaryCells: 0,
    glossaryUnrestored: 0,
    glossarySkipped: 0,
    pauses: 0,
    kept: { formulas: counts.formula, values: counts.value, text: counts.keptText },
    firstError: '',
    stopError: '',
    stopped: ''
  };
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(15000)) throw userError_('Another translation is being set up in this spreadsheet. Try again in a moment.');
  try {
    prepareOutput_(job, sheet, block, values, formulas);
  } finally {
    lock.releaseLock();
  }
  rememberLanguages_(source, target);
  return job;
}

/** The part of a range that holds data (selections of whole columns or rows are trimmed). */
function dataPart_(sheet, range) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const r1 = range.getRow();
  const c1 = range.getColumn();
  const r2 = Math.min(range.getLastRow(), lastRow);
  const c2 = Math.min(range.getLastColumn(), lastCol);
  if (r1 > r2 || c1 > c2) return null;
  return sheet.getRange(r1, c1, r2 - r1 + 1, c2 - c1 + 1);
}

/** What a cell holds: text to translate, other text kept as it is, a formula, another value or nothing. */
function cellKind_(value, formula) {
  if (formula) return 'formula';
  if (value === '' || value === null || value === undefined) return 'blank';
  if (typeof value !== 'string') return 'value';
  return isTranslatable_(value) ? 'text' : 'keptText';
}

/** Text with letters that is not an email address or a link. */
function isTranslatable_(text) {
  const trimmed = String(text).trim();
  if (!trimmed || !/\p{L}/u.test(trimmed)) return false;
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(trimmed)) return false;
  return !/^(https?:\/\/|www\.)\S+$/i.test(trimmed);
}

function countKinds_(values, formulas) {
  const counts = { text: 0, keptText: 0, formula: 0, value: 0, blank: 0 };
  values.forEach((row, i) => row.forEach((value, j) => {
    counts[cellKind_(value, formulas[i][j])]++;
  }));
  return counts;
}

/**
 * Replace mode writes over the original cells. New columns are inserted right of the selection
 * (nothing is overwritten); a new sheet gets the same cell addresses. Both copy the cells that are
 * not translated (numbers, dates, links; formulas as values in new columns, as formulas in a new
 * sheet) and, when "preserve formatting" is on, the formats and column widths.
 */
function prepareOutput_(job, sheet, block, values, formulas) {
  if (job.mode === 'replace') {
    job.outSheetId = job.sheetId;
    job.outSheetName = job.sheetName;
    job.outRow = job.row;
    job.outCol = job.col;
    return;
  }
  const ss = sheet.getParent();
  let out;
  if (job.mode === 'new_column') {
    sheet.insertColumnsAfter(job.col + job.numCols - 1, job.numCols);
    out = sheet;
    job.outCol = job.col + job.numCols;
  } else {
    out = ss.insertSheet(uniqueSheetName_(ss, sheet.getName() + ' (' + job.target.toUpperCase() + ')'), sheet.getIndex());
    sheet.activate();
    job.outCol = job.col;
    if (out.getMaxRows() < job.row + job.numRows - 1) out.insertRowsAfter(out.getMaxRows(), job.row + job.numRows - 1 - out.getMaxRows());
    if (out.getMaxColumns() < job.col + job.numCols - 1) out.insertColumnsAfter(out.getMaxColumns(), job.col + job.numCols - 1 - out.getMaxColumns());
    if (sheet.getFrozenRows()) out.setFrozenRows(sheet.getFrozenRows());
    if (sheet.getFrozenColumns()) out.setFrozenColumns(sheet.getFrozenColumns());
  }
  job.outRow = job.row;
  job.outSheetId = out.getSheetId();
  job.outSheetName = out.getName();
  const target = out.getRange(job.outRow, job.outCol, job.numRows, job.numCols);
  const formats = job.preserve ? block.getNumberFormats() : null;
  if (job.preserve) {
    block.copyTo(target, { formatOnly: true });
    for (let k = 0; k < job.numCols; k++) out.setColumnWidth(job.outCol + k, sheet.getColumnWidth(job.col + k));
  }
  target.setValues(values.map((row, i) => row.map((value, j) => {
    const kind = cellKind_(value, formulas[i][j]);
    const plainText = formats ? formats[i][j] === '@' : false;
    if (kind === 'text' || kind === 'blank') return '';
    if (kind === 'formula' && job.mode === 'new_sheet') return formulas[i][j];
    return toCellInput_(value, plainText);
  })));
  if (job.mode === 'new_column') {
    const language = languageName_(job.target);
    out.getRange(job.outRow, job.outCol, 1, job.numCols).setNotes([values[0].map((value, j) =>
      'TranslateFlow: ' + language + ' translation of column ' + columnLetter_(job.col + j) + '.')]);
  }
}

/**
 * Translates the next cells of a job for at most `budgetMs`, writes them, and reports progress.
 * Every distinct text is translated once: from the translation memory when it is on (texts holding
 * glossary terms always go to Google, so a translation remembered before a term was added to the
 * glossary cannot undo its protection), otherwise in batches through translateTexts_.
 */
function processChunk_(job, budgetMs) {
  const started = Date.now();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetById(job.sheetId);
  const out = ss.getSheetById(job.outSheetId);
  if (!sheet || !out) throw userError_('A sheet used by this translation was deleted, so it was stopped.');
  const block = sheet.getRange(job.row, job.col, job.numRows, job.numCols);
  const values = block.getValues();
  const formulas = block.getFormulas();
  const formats = job.mode === 'replace' || job.preserve ? block.getNumberFormats() : null;
  const pending = [];
  values.forEach((row, i) => row.forEach((value, j) => {
    const position = i * job.numCols + j;
    if (position >= job.position && cellKind_(value, formulas[i][j]) === 'text') pending.push({ i: i, j: j, position: position, text: value });
  }));
  job.total = job.next + pending.length;

  const memory = job.memory ? loadTranslationMemory_(job.source, job.target) : null;
  const matchers = job.glossary ? buildGlossaryMatchers_(getGlossaryTerms_()) : [];
  const plans = {};
  const toTranslate = [];
  const originals = [];
  pending.forEach(cell => {
    if (Object.prototype.hasOwnProperty.call(plans, cell.text)) return;
    const guarded = matchers.length ? protectGlossaryTerms_(cell.text, matchers) : { text: cell.text, tokens: {}, skipped: false };
    const plan = { tokens: guarded.tokens, skipped: guarded.skipped, protectsTerms: Object.keys(guarded.tokens).length > 0 };
    if (memory && !plan.protectsTerms && Object.prototype.hasOwnProperty.call(memory, cell.text)) {
      plan.remembered = memory[cell.text];
    } else {
      plan.index = toTranslate.length;
      toTranslate.push(guarded.text);
      originals.push(cell.text);
    }
    plans[cell.text] = plan;
  });

  const outcome = toTranslate.length
    ? translateTexts_(toTranslate, job.source, job.target, started + budgetMs)
    : { results: [], stopped: '', stopError: '', failedError: '' };
  outcome.results.forEach((result, index) => {
    if (typeof result === 'string') job.characters += originals[index].length;
  });

  const written = [];
  const memoryEntries = [];
  const remembered = {};
  let handled = 0;
  for (let k = 0; k < pending.length; k++) {
    const cell = pending[k];
    const plan = plans[cell.text];
    let translation = plan.remembered;
    if (translation === undefined) {
      const result = outcome.results[plan.index];
      if (result === undefined) break; // not reached in this chunk
      if (result === null) {
        job.failed++;
        if (!job.firstError) job.firstError = outcome.failedError;
      } else {
        const restored = restoreGlossaryTerms_(result, plan.tokens);
        translation = restored.text;
        if (plan.protectsTerms) job.glossaryCells++;
        if (restored.missing > 0) job.glossaryUnrestored++;
        if (plan.skipped) job.glossarySkipped++;
        if (memory && !plan.protectsTerms && !remembered[cell.text]) {
          remembered[cell.text] = true;
          memoryEntries.push([job.source, job.target, cell.text, translation]);
        }
      }
    } else {
      job.memoryHits++;
    }
    if (translation !== undefined) {
      written.push({ i: cell.i, j: cell.j, value: translation });
      job.translated++;
    }
    job.position = cell.position + 1;
    job.next++;
    handled++;
  }

  let retryAfterMs = 0;
  if (outcome.stopped === 'rate') {
    job.pauses++;
    retryAfterMs = Math.min(30000, 5000 * job.pauses);
    if (job.pauses > 6) job.stopped = 'busy';
  } else if (outcome.stopped) {
    job.stopped = outcome.stopped;
    job.stopError = outcome.stopError;
  }
  writeCells_(out, written.map(cell => ({
    row: job.outRow + cell.i,
    col: job.outCol + cell.j,
    value: toCellInput_(cell.value, formats ? formats[cell.i][cell.j] === '@' : false)
  })));
  saveTranslationMemory_(memoryEntries);
  const done = handled === pending.length || !!job.stopped;
  if (done) finishJob_(job, out);
  return {
    success: true,
    done: done,
    job: job,
    translatedCount: job.translated,
    totalCells: job.total,
    failedCount: job.failed,
    memoryHits: job.memoryHits,
    retryAfterMs: done ? 0 : retryAfterMs,
    outputSheet: job.outSheetName,
    outputRange: columnLetter_(job.outCol) + job.outRow + ':' + columnLetter_(job.outCol + job.numCols - 1) + (job.outRow + job.numRows - 1),
    message: done ? finalMessage_(job) : 'Translated ' + job.next + ' of ' + job.total + ' cells…'
  };
}

function finishJob_(job, out) {
  if (job.mode === 'new_sheet' && job.translated) out.activate();
  const notes = [];
  if (job.stopped) notes.push(job.stopped === 'daily' ? 'Stopped: daily translation limit reached' : job.stopped === 'busy' ? 'Stopped: Google Translate was busy' : 'Stopped: language not supported');
  if (job.failed) notes.push(job.failed + ' cell(s) failed');
  if (job.memoryHits) notes.push(job.memoryHits + ' from translation memory');
  if (job.glossaryCells) notes.push('glossary terms kept in ' + job.glossaryCells + ' cell(s)');
  logHistory_({
    type: job.type,
    source: job.source,
    target: job.target,
    cells: job.translated,
    characters: job.characters,
    from: job.sheetName + '!' + columnLetter_(job.col) + job.row + ':' + columnLetter_(job.col + job.numCols - 1) + (job.row + job.numRows - 1),
    to: job.mode === 'replace' ? 'Replaced in place' : job.outSheetName + '!' + columnLetter_(job.outCol) + job.outRow + ':' +
      columnLetter_(job.outCol + job.numCols - 1) + (job.outRow + job.numRows - 1),
    notes: notes.join('; ')
  });
}

function finalMessage_(job) {
  const from = job.source === 'auto' ? '' : ' from ' + languageName_(job.source);
  const where = job.mode === 'new_sheet' ? 'into the new sheet "' + job.outSheetName + '"' :
    job.mode === 'replace' ? 'in place' : job.numCols === 1 ? 'into the new column ' + columnLetter_(job.outCol) :
      'into new columns ' + columnLetter_(job.outCol) + ':' + columnLetter_(job.outCol + job.numCols - 1);
  let message;
  if (job.stopped === 'daily') {
    message = 'Google\'s daily translation limit for your account was reached after ' + job.translated + ' of ' + job.total +
      ' cells. The rest were left untranslated; run the translation again tomorrow.';
  } else if (job.stopped === 'busy') {
    message = 'Google Translate is busy. Translated ' + job.translated + ' of ' + job.total + ' cells; try again in a few minutes.';
  } else if (job.stopped === 'language') {
    message = 'Google Translate could not translate' + from + ' to ' + languageName_(job.target) + ': ' + job.stopError;
  } else {
    message = 'Translated ' + plural_(job.translated, 'cell') + from + ' to ' + languageName_(job.target) + ' ' + where + '.';
  }
  if (job.memoryHits) {
    message += ' ' + job.memoryHits + (job.memoryHits === 1 ? ' came from translation memory and was' : ' came from translation memory and were') + ' not re-translated.';
  }
  if (job.glossaryCells) message += ' Glossary terms were kept unchanged in ' + plural_(job.glossaryCells, 'cell') + '.';
  if (job.glossaryUnrestored) {
    message += ' ' + plural_(job.glossaryUnrestored, 'cell') + ' came back without every protected term intact; check ' + (job.glossaryUnrestored === 1 ? 'it' : 'them') + '.';
  }
  if (job.glossarySkipped) {
    message += ' ' + plural_(job.glossarySkipped, 'cell') + ' already contained text shaped like a protection marker and ' +
      (job.glossarySkipped === 1 ? 'was' : 'were') + ' translated without glossary protection.';
  }
  if (job.failed) message += ' ' + plural_(job.failed, 'cell') + ' could not be translated and kept the original text (' + job.firstError + ').';
  const kept = [];
  if (job.kept.formulas) kept.push(plural_(job.kept.formulas, 'formula'));
  if (job.kept.values) kept.push(plural_(job.kept.values, 'number or date', 'numbers or dates'));
  if (job.kept.text) kept.push(plural_(job.kept.text, 'cell') + ' without words (codes, emails, links)');
  if (kept.length) message += ' Left as they are: ' + kept.join(', ') + '.';
  return message;
}

/** Re-checks a job sent back by the sidebar. */
function restoreJob_(job) {
  const invalid = () => userError_('This translation can no longer be continued. Start it again.');
  if (!job || typeof job !== 'object' || job.version !== JOB_VERSION) throw invalid();
  const numbers = ['sheetId', 'row', 'col', 'numRows', 'numCols', 'position', 'next', 'translated', 'failed', 'characters', 'memoryHits',
    'glossaryCells', 'glossaryUnrestored', 'glossarySkipped', 'pauses', 'total', 'outSheetId', 'outRow', 'outCol'];
  numbers.forEach(key => {
    if (typeof job[key] !== 'number' || !isFinite(job[key]) || job[key] < 0) throw invalid();
  });
  if (!Object.prototype.hasOwnProperty.call(OUTPUT_MODES, job.mode) || !normalizeLanguage_(job.source, true) || !normalizeLanguage_(job.target, false)) {
    throw invalid();
  }
  if (job.stopped) throw userError_('This translation has already stopped. Start it again.');
  job.glossary = job.glossary === true;
  job.memory = job.memory === true;
  job.firstError = String(job.firstError || '');
  job.stopError = String(job.stopError || '');
  job.kept = job.kept && typeof job.kept === 'object' ? job.kept : { formulas: 0, values: 0, text: 0 };
  return job;
}

/** Runs a job in one execution until it is done or the time budget is used up. */
function runJobToEnd_(job, budgetMs) {
  const started = Date.now();
  let result = processChunk_(job, budgetMs);
  while (!result.done) {
    const remaining = budgetMs - (Date.now() - started);
    if (remaining < 10000) break;
    if (result.retryAfterMs) Utilities.sleep(Math.min(result.retryAfterMs, remaining - 5000));
    result = processChunk_(result.job, budgetMs - (Date.now() - started));
  }
  return result;
}

// ---------------------------------------------------------------------------
// Calling Google Translate
// ---------------------------------------------------------------------------

/** Translates one text: long text in pieces of at most 4,500 characters, surrounding spaces kept. */
function translateText_(text, source, target) {
  return splitForTranslation_(text, MAX_PIECE_LENGTH).map(piece => {
    const core = piece.trim();
    return core ? withSpacesOf_(piece, translateWithRetry_(core, source, target)) : piece;
  }).join('');
}

/** The translation with the leading and trailing whitespace of the original text. */
function withSpacesOf_(original, translation) {
  const text = String(original);
  const lead = text.match(/^\s*/)[0];
  const trail = text.slice(lead.length).match(/\s*$/)[0];
  return lead + String(translation).trim() + trail;
}

/** LanguageApp.translate with a short back-off when Google asks to slow down. */
function translateWithRetry_(text, source, target) {
  const attempts = 3;
  for (let attempt = 1; ; attempt++) {
    try {
      const result = LanguageApp.translate(text, source === 'auto' ? '' : source, target, { contentType: 'text' });
      return decodeEntities_(String(result), text);
    } catch (error) {
      if (translateErrorKind_(error) !== 'rate' || attempt >= attempts) throw error;
      Utilities.sleep(1000 * Math.pow(2, attempt - 1));
    }
  }
}

function translateErrorKind_(error) {
  const message = errorMessage_(error);
  if (/for one day|per day|daily/i.test(message)) return 'daily';
  if (/too many times|rate limit|short time|try again later/i.test(message)) return 'rate';
  if (/language/i.test(message)) return 'language';
  return 'other';
}

/** Splits text longer than `max` characters at line, sentence or word boundaries. */
function splitForTranslation_(text, max) {
  const pieces = [];
  let rest = String(text);
  while (rest.length > max) {
    let cut = rest.lastIndexOf('\n', max);
    if (cut < max / 2) cut = Math.max(rest.lastIndexOf('. ', max), rest.lastIndexOf('! ', max), rest.lastIndexOf('? ', max), rest.lastIndexOf('。', max));
    if (cut < max / 2) cut = rest.lastIndexOf(' ', max);
    if (cut < max / 2) cut = max - 1;
    pieces.push(rest.slice(0, cut + 1));
    rest = rest.slice(cut + 1);
  }
  if (rest) pieces.push(rest);
  return pieces;
}

/** Google Translate can return HTML entities such as &#39;; turn them back into characters. */
function decodeEntities_(text, original) {
  if (text.indexOf('&') < 0) return text;
  const named = { quot: '"', apos: '\'', amp: '&', lt: '<', gt: '>', nbsp: ' ' };
  return text.replace(/&(#\d+|#x[0-9a-f]+|quot|apos|amp|lt|gt|nbsp);/gi, (entity, name) => {
    if (original.indexOf(entity) >= 0) return entity;
    const lower = name.toLowerCase();
    if (lower.charAt(0) !== '#') return named[lower];
    const code = lower.charAt(1) === 'x' ? parseInt(lower.slice(2), 16) : parseInt(lower.slice(1), 10);
    return code > 0 && code < 0x110000 ? String.fromCodePoint(code) : entity;
  });
}

// ---------------------------------------------------------------------------
// Writing cells
// ---------------------------------------------------------------------------

/** Writes cells in runs of adjacent cells, by row or by column, whichever needs fewer calls. */
function writeCells_(sheet, cells) {
  if (!cells.length) return;
  const byColumn = buildRuns_(cells, true);
  const byRow = buildRuns_(cells, false);
  const columnwise = byColumn.length <= byRow.length;
  (columnwise ? byColumn : byRow).forEach(run => {
    if (columnwise) sheet.getRange(run.start, run.fixed, run.cells.length, 1).setValues(run.cells.map(cell => [cell.value]));
    else sheet.getRange(run.fixed, run.start, 1, run.cells.length).setValues([run.cells.map(cell => cell.value)]);
  });
}

function buildRuns_(cells, columnwise) {
  const groups = {};
  cells.forEach(cell => {
    const fixed = columnwise ? cell.col : cell.row;
    (groups[fixed] = groups[fixed] || []).push(cell);
  });
  const runs = [];
  Object.keys(groups).forEach(fixed => {
    const position = cell => (columnwise ? cell.row : cell.col);
    let run = null;
    groups[fixed].sort((a, b) => position(a) - position(b)).forEach(cell => {
      const at = position(cell);
      if (run && at === run.end + 1) {
        run.cells.push(cell);
        run.end = at;
      } else {
        run = { fixed: Number(fixed), start: at, end: at, cells: [cell] };
        runs.push(run);
      }
    });
  });
  return runs;
}

/**
 * Text that Sheets would turn into a number, date or formula is written as text (with a leading
 * apostrophe, which Sheets does not keep in the value), so a translation or a remembered text can
 * never become a live formula.
 */
function toCellInput_(value, plainText) {
  if (typeof value !== 'string' || value === '' || plainText) return value;
  return TEXT_MARKER_PATTERNS.some(pattern => pattern.test(value)) ? '\'' + value : value;
}
