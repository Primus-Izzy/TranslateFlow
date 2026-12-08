// Browser test of the TranslateFlow sidebar and Settings with a realistic product list: live
// selection info, translating into new columns and in place (with its confirmation), the glossary
// and translation memory, chunked progress with Stop, detection, Text Mode and history. The
// generic ui.test.mjs only clicks through sample data.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();
const midnightNY = (y, m, d) => new Date(Date.UTC(y, m - 1, d, 5));
const DELIMITER = '\n@@@\n';
const segments = fn => (text, from, to) => text.split(DELIMITER).map(part => fn(part, from, to)).join(DELIMITER);

const PRODUCTS = () => [
  ['Product', 'Description', 'Price', 'Added'],
  ['Mug', 'A big <b>red</b> Acme mug', 12.5, midnightNY(2024, 1, 15)],
  ['Pen', '=A3&" set"', 3, midnightNY(2024, 2, 1)],
  ['Lamp', 'Bright desk lamp', 40, midnightNY(2024, 3, 9)],
];

async function openUi(browser, rt, ui, viewport = { width: 300, height: 1400 }, beforeCall = null) {
  const page = await browser.newPage({ viewport });
  const errors = [];
  const host = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => {
    errors.push(`unexpected browser dialog: ${d.message()}`);
    d.dismiss();
  });
  let inflight = 0;
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    inflight++;
    try {
      if (beforeCall) await beforeCall(name);
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      if (/TypeError|ReferenceError|is not a function|is not defined/.test(`${e.name} ${e.message}`)) errors.push(`server bug: ${name}: ${e.message}`);
      return JSON.stringify({ ok: false, error: e.message });
    } finally {
      inflight--;
    }
  });
  await page.exposeBinding('__gasHost', async (_source, action) => {
    host.push(action);
  });
  const names = JSON.stringify(rt.functionNames().filter(n => !n.endsWith('_')));
  const bridge = `<script>(function () {
    function runner(onOk, onFail) {
      var r = { withSuccessHandler: function (f) { return runner(f, onFail); }, withFailureHandler: function (f) { return runner(onOk, f); } };
      ${names}.forEach(function (n) {
        r[n] = function () {
          window.__gasCall(n, JSON.stringify([].slice.call(arguments))).then(function (raw) {
            var res = JSON.parse(raw);
            setTimeout(function () { if (res.ok) { if (onOk) onOk(res.value); } else if (onFail) { onFail(new Error(res.error)); } }, 0);
          });
        };
      });
      return r;
    }
    window.google = { script: { run: runner(null, null), host: { close: function () { window.__gasHost('close'); } } } };
  })();</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  const settle = async () => {
    await page.waitForTimeout(150);
    for (let i = 0; i < 200 && inflight > 0; i++) await page.waitForTimeout(50);
    await page.waitForTimeout(250);
  };
  await settle();
  return { page, errors, host, settle };
}

test('the sidebar translates the live selection, protects glossary terms, remembers translations and keeps a history', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Shop', sheets: { Products: PRODUCTS() } },
    translate: segments((text, from, to) => `${to.toUpperCase()}: ${text}`),
  });
  rt.select('Products!A1:A4');
  rt.call('openSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    const alertText = () => page.textContent('#alert-area');

    assert.match(await page.textContent('#selection-info'), /Products!A1:A4: 4 cells with text/);
    assert.equal(await page.inputValue('#source-language'), 'auto');
    assert.equal(await page.locator('#target-language option[value="auto"]').count(), 0, 'Auto-detect is not offered as a target');
    assert.equal(await page.locator('#text-target-language option[value="auto"]').count(), 0);
    assert.equal(await page.isChecked('#output-new-column'), true);
    assert.match(await page.textContent('#output-hint'), /inserted next to the selection, so no data is overwritten/);
    const tabTops = await page.$$eval('.tab', tabs => tabs.map(tab => tab.getBoundingClientRect().top));
    assert.equal(new Set(tabTops).size, 1, 'the four tabs fit on one row at 300 px');

    // Glossary: terms are listed escaped and removed with their own button
    await page.click('.tab[data-tab="glossary"]');
    await settle();
    await page.fill('#glossary-term', 'Acme');
    await page.press('#glossary-term', 'Enter');
    await settle();
    await page.fill('#glossary-term', "O'Reilly <b>x</b>");
    await page.click('#glossary-tab button:has-text("Add Term")');
    await settle();
    assert.match(await alertText(), /Glossary saved with 2 term\(s\)/);
    assert.equal(await page.locator('#glossary-list b').count(), 0, 'terms are escaped');
    assert.match(await page.textContent('#glossary-list'), /O'Reilly <b>x<\/b>/);
    await page.click('[aria-label="Remove O\'Reilly <b>x</b>"]');
    await settle();
    assert.deepEqual(rt.callFromClient('getGlossary').terms, ['Acme'], 'the Remove button works for a term with an apostrophe');

    // The user selects other cells; Refresh picks them up (escaped sample text)
    await page.click('.tab[data-tab="translate"]');
    rt.select('Products!B1:B4');
    await page.click('#refresh-selection');
    await settle();
    assert.match(await page.textContent('#selection-info'), /Products!B1:B4: 3 cells with text \(1 formula left as they are\)/);
    assert.equal(await page.locator('#selection-info strong').count(), 1, 'only the range is bold; sheet text is escaped');

    await page.selectOption('#target-language', 'es');
    await page.click('#translate-btn');
    await settle();
    assert.match(await alertText(), /Translated 3 cells to Spanish into the new column C\. Glossary terms were kept unchanged in 1 cell\. Left as they are: 1 formula\./);
    assert.deepEqual(rt.values('Products').map(row => row[2]), ['ES: Description', 'ES: A big <b>red</b> Acme mug', 'Pen set', 'ES: Bright desk lamp']);
    assert.deepEqual(rt.values('Products').map(row => row[3]), ['Price', 12.5, 3, 40], 'Price moved right instead of being overwritten');
    assert.ok(!rt.state.translations.some(t => /Acme/.test(t.text)), 'the glossary term was never sent');

    // In place: a confirmation first; Cancel changes nothing
    rt.select('Products!A2:A4');
    await page.click('#refresh-selection');
    await settle();
    await page.selectOption('#target-language', 'fr');
    await page.check('#output-replace');
    assert.equal(await page.isVisible('#preserve-row'), false, 'formatting does not apply in place');
    await page.click('#translate-btn');
    assert.match(await page.textContent('#confirm-text'), /overwrite the text in Products!A2:A4/);
    await page.click('#confirm-cancel');
    assert.equal(await alertText(), 'Cancelled. Nothing was changed.');
    assert.equal(rt.values('Products')[1][0], 'Mug');
    await page.click('#translate-btn');
    await page.click('#confirm-ok');
    await settle();
    assert.match(await alertText(), /Translated 3 cells to French in place\./);
    assert.deepEqual(rt.values('Products').slice(1).map(row => row[0]), ['FR: Mug', 'FR: Pen', 'FR: Lamp']);
    assert.equal(rt.values('Products')[2][1], 'FR: Pen set', 'the formula follows the translated cell');

    // Detect (Google's DETECTLANGUAGE is not available in the test runtime)
    await page.click('#detect-btn');
    await settle();
    assert.match(await page.textContent('#detect-result'), /Google Sheets could not detect the language/);

    // Memory statistics and Clear Memory with its confirmation
    await page.click('.tab[data-tab="glossary"]');
    await settle();
    assert.match(await page.textContent('#memory-stats'), /5 remembered translation\(s\): Auto-detect → Spanish \(2\), Auto-detect → French \(3\)/);
    await page.click('#glossary-tab button:has-text("Clear Memory")');
    await page.click('#confirm-ok');
    await settle();
    assert.match(await alertText(), /Translation memory cleared\./);
    assert.equal(await page.textContent('#memory-stats'), 'Nothing remembered yet.');
    await page.uncheck('#use-glossary');
    await settle();
    assert.equal(rt.callFromClient('getSettings').useGlossary, false);

    // Text Mode
    await page.click('.tab[data-tab="text"]');
    await page.fill('#input-text', 'Good morning, team');
    await page.selectOption('#text-target-language', 'de');
    await page.click('#text-translate-btn');
    await settle();
    assert.match(await page.textContent('#text-translation-result'), /Auto-detect → German/);
    assert.equal(await page.textContent('#text-output'), 'DE: Good morning, team');

    // History
    await page.click('.tab[data-tab="history"]');
    await settle();
    assert.equal(await page.locator('#history-list .history-item').count(), 3);
    assert.match(await page.textContent('#history-list'), /Auto-detect → German.*Text: 1 cell, 18 characters sent/s);
    await page.click('#history-tab button:has-text("Open history sheet")');
    await settle();
    assert.equal(rt.eval('SpreadsheetApp.getActiveSheet().getName()'), 'TranslateFlow History');
    await page.click('#history-tab button:has-text("Clear History")');
    await page.click('#confirm-ok');
    await settle();
    assert.match(await page.textContent('#history-list'), /No Translation History/);

    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('large selections show progress in chunks and can be stopped; Settings are saved without touching the glossary switch', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const paragraph = i => `Paragraph ${i}. ${'Lorem ipsum dolor sit amet. '.repeat(80)}`;
  const rows = [['Phrase'], ...Array.from({ length: 30 }, (_, i) => [paragraph(i + 1)])];
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Big', sheets: { Data: rows } },
    translate: (text, from, to) => {
      rt.context.__offset += 10000;
      const until = Date.now() + 40;
      while (Date.now() < until) {
        // keep each batch visible long enough to click Stop
      }
      return segments(part => `${to}: ${part}`)(text, from, to);
    },
  });
  rt.eval('(() => { const real = Date.now; globalThis.__offset = 0; Date.now = () => real() + globalThis.__offset; })()');
  rt.select('Data!A1:A31');
  rt.call('openSidebar');
  const browser = await pw.chromium.launch();
  try {
    // The second chunk is held back until Stop has been clicked, so the test does not race the server's
    // synchronous work (Playwright's own commands are served by the same Node process).
    let releaseSecondChunk;
    const secondChunkGate = new Promise(resolve => { releaseSecondChunk = resolve; });
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi(), undefined, name => (name === 'continueTranslation' ? secondChunkGate : null));
    await page.selectOption('#target-language', 'it');
    await page.click('#translate-btn');
    await page.waitForFunction(() => /Translated [1-9]\d* of 31 cells/.test(document.getElementById('progress-text').textContent));
    assert.equal(await page.isEnabled('#translate-btn'), false, 'Translate is disabled while a translation runs');
    await page.click('#stop-btn');
    releaseSecondChunk();
    await settle();
    const message = await page.textContent('#alert-area');
    const stopped = /Stopped after (\d+) of 31 cells\. The cells already translated are kept\./.exec(message);
    assert.ok(stopped, message);
    const done = Number(stopped[1]);
    assert.ok(done > 0 && done < 31);
    const translated = rt.values('Data').map(row => row[1]).filter(value => /^it: /.test(value));
    assert.equal(translated.length, done, 'the translated cells are in the sheet');
    assert.equal(await page.isVisible('#translation-progress'), false);
    assert.equal(await page.isEnabled('#translate-btn'), true);
    assert.deepEqual(errors, []);

    rt.callFromClient('saveSettings', { useGlossary: false });
    rt.call('openSettings');
    const settings = await openUi(browser, rt, rt.lastUi());
    assert.equal(await settings.page.locator('#batch-size').count(), 0, 'no Batch Size field');
    assert.equal(await settings.page.inputValue('#default-source-language'), 'auto');
    assert.equal(await settings.page.isChecked('#enable-history'), true, 'history is on by default, as it really is');
    await settings.page.selectOption('#default-source-language', 'en');
    await settings.page.selectOption('#default-target-language', 'en');
    await settings.page.click('#save-btn');
    await settings.settle();
    assert.match(await settings.page.textContent('#settings-alert'), /must be different/);
    await settings.page.selectOption('#default-target-language', 'ja');
    await settings.page.selectOption('#output-mode', 'new_sheet');
    await settings.page.uncheck('#enable-history');
    await settings.page.click('#save-btn');
    await settings.settle();
    assert.match(await settings.page.textContent('#settings-alert'), /Settings saved\./);
    assert.deepEqual(rt.callFromClient('getSettings'), {
      defaultSourceLanguage: 'en', defaultTargetLanguage: 'ja', outputMode: 'new_sheet', preserveFormatting: true, enableHistory: false, useGlossary: false, useMemory: true,
    });
    await settings.page.click('button:has-text("Back to TranslateFlow")');
    await settings.settle();
    assert.equal(rt.lastUi().title, 'TranslateFlow - Translation Tool', 'the main sidebar opens again');
    assert.deepEqual(settings.errors, []);
  } finally {
    await browser.close();
  }
});
