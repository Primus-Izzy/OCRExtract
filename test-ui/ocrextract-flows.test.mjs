// Browser test of the OCRExtract sidebar's main flows with realistic files: upload one scan and save
// its text, reject an unsupported file, bulk-process receipts into their sheet (skipping a file of
// the wrong type), extract invoice fields and a table, check the history and change settings.
// The second test picks files in Google Drive: the sidebar opens the picker dialog (src/Picker.html),
// which runs here against a fake of Google's api.js and picker, hands the picked files to the
// server and closes; the sidebar collects them and extracts them.
// Google Drive's OCR is the fake from test/fake-ocr.mjs. The generic ui.test.mjs cannot choose files.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright, bridgeScript } from '../tools/ui-harness.mjs';
import { installFakeOcr } from '../test/fake-ocr.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();

const TEXTS = {
  'letter.png': 'Dear customer,\n\nYour order <b>#1042</b> has shipped.\n\n\n\nKind regards',
  'receipt-1.jpg': 'CORNER CAFE\n03/15/2024 08:42 AM\nLatte 4.50\nTax 0.36\nTOTAL 4.86',
  'receipt-2.png': 'GREEN GROCER\n03/16/2024 17:05\nApples 3.20\nTax 0.00\nTotal: 3.20',
  'invoice.pdf': 'ACME Supplies Ltd\nInvoice No: INV-2024-0042\nInvoice Date: 03/15/2024\nSubtotal: $125.00\nTotal Due: $135.00\nbilling@acme.example',
  'prices.png': 'Item\tQty\tPrice\nWidget\t10\t12.50\nGadget\t2\t99.00',
};
const file = (name, mimeType = 'image/png') => ({ name, mimeType, buffer: Buffer.from(`fake ${name} bytes`) });

const API_JS = 'https://apis.google.com/js/api.js';

/**
 * Google's api.js and file picker, faked with the same names and constant values. It records the
 * calls the page makes (window.__pickerCalls); once the picker is shown, window.__pick(action, docs)
 * answers like Google's picker does.
 */
const FAKE_PICKER_API = `(function () {
  var calls = window.__pickerCalls = [];
  function recorder(name) {
    return function () { calls.push([name].concat([].slice.call(arguments))); return this; };
  }
  function DocsView(viewId) { calls.push(['DocsView', viewId]); }
  ['setMimeTypes', 'setIncludeFolders', 'setSelectFolderEnabled', 'setMode'].forEach(function (m) { DocsView.prototype[m] = recorder('view.' + m); });
  function PickerBuilder() { calls.push(['PickerBuilder']); }
  ['addView', 'hideTitleBar', 'setOAuthToken', 'setDeveloperKey', 'setAppId', 'setOrigin', 'setSize', 'enableFeature', 'setMaxItems'].forEach(function (m) { PickerBuilder.prototype[m] = recorder(m); });
  PickerBuilder.prototype.setCallback = function (callback) { calls.push(['setCallback']); this.callback = callback; return this; };
  PickerBuilder.prototype.build = function () {
    var callback = this.callback;
    return {
      setVisible: function (visible) {
        calls.push(['setVisible', visible]);
        window.__pick = function (action, docs) {
          var data = { action: action };
          if (docs) data.docs = docs;
          callback(data);
        };
      }
    };
  };
  window.gapi = {
    load: function (name, options) {
      calls.push(['gapi.load', name]);
      window.google.picker = {
        DocsView: DocsView, PickerBuilder: PickerBuilder,
        ViewId: { DOCS: 'all' }, DocsViewMode: { GRID: 'grid', LIST: 'list' },
        Feature: { MULTISELECT_ENABLED: 'multiselectEnabled', NAV_HIDDEN: 'navHidden' },
        Response: { ACTION: 'action', DOCUMENTS: 'docs' },
        Action: { PICKED: 'picked', CANCEL: 'cancel', LOADED: 'loaded' },
        Document: { ID: 'id', NAME: 'name', MIME_TYPE: 'mimeType', URL: 'url' }
      };
      setTimeout(options.callback, 0);
    }
  };
})();`;

/**
 * Shows a sidebar or dialog (an rt.state.ui entry) in a new page, with google.script.run wired to
 * the server code. apiJs is what https://apis.google.com/js/api.js returns (null: it fails to load);
 * every other request fails. Returns the page, the problems seen (errors), the errors the server
 * threw (serverErrors), the server calls made ({name, args}) and the google.script.host calls (host).
 */
async function openUi(browser, rt, ui, { apiJs = FAKE_PICKER_API } = {}) {
  const viewport = ui.type === 'sidebar' ? { width: 300, height: 1600 } : { width: Number(ui.width), height: Number(ui.height) };
  const page = await browser.newPage({ viewport });
  const errors = [];
  const serverErrors = [];
  const calls = [];
  const host = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && !/Failed to load resource|net::ERR_/.test(m.text()) && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => d.accept());
  await page.route('**/*', route => {
    const url = route.request().url();
    if (url === API_JS && apiJs) return route.fulfill({ status: 200, contentType: 'application/javascript', body: apiJs });
    if (/^(data:|blob:|about:blank)/.test(url)) return route.continue();
    return route.abort();
  });
  let inflight = 0;
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    inflight++;
    const args = JSON.parse(argsJson);
    calls.push({ name, args });
    try {
      const value = rt.callFromClient(name, ...args);
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      serverErrors.push(`${name}: ${e.message}`);
      return JSON.stringify({ ok: false, error: e.message });
    } finally {
      inflight--;
    }
  });
  await page.exposeBinding('__gasHost', async (_source, action) => {
    host.push(action);
  });
  const bridge = `<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  const settle = async () => {
    await page.waitForTimeout(200);
    for (let i = 0; i < 200 && inflight > 0; i++) await page.waitForTimeout(50);
    await page.waitForTimeout(300);
  };
  await settle();
  return { page, errors, serverErrors, calls, host, settle };
}

test('sidebar flows: single file, bulk receipts, structured invoice and table, history, settings', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC);
  rt.open('FULL');
  const calls = installFakeOcr(rt, TEXTS);
  rt.call('showSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, serverErrors, settle } = await openUi(browser, rt, rt.lastUi());
    const message = () => page.textContent('#status-message');

    // Single file: extract, show the cleaned text, save it.
    await page.click('#single-extract-btn');
    assert.match(await message(), /Choose an image or PDF file first/);
    await page.setInputFiles('#single-file', file('IMG_0001.heic', 'image/heic'));
    await page.click('#single-extract-btn');
    assert.match(await message(), /"IMG_0001\.heic" is not a JPEG, PNG, GIF or PDF file/);
    assert.equal(calls.created.length, 0, 'rejected before upload');
    await page.setInputFiles('#single-file', file('letter.png'));
    await page.selectOption('#single-language', 'en');
    await page.click('#single-extract-btn');
    await settle();
    assert.match(await message(), /Text extracted from letter\.png \(\d+ characters\)/);
    assert.equal(await page.textContent('#single-extracted-text'), 'Dear customer,\n\nYour order <b>#1042</b> has shipped.\n\nKind regards');
    assert.deepEqual(calls.created[0].options, { ocrLanguage: 'en' });
    assert.deepEqual(calls.trashed.map(t => t.id), ['ocr-doc-1']);
    await page.click('button:text-is("Save to Sheet")');
    await settle();
    assert.match(await message(), /Saved to the "OCR_Results" sheet, row 2\./);
    assert.equal(rt.values('OCR_Results')[1][0], 'letter.png');

    // Bulk: two receipts and a text file that is skipped.
    await page.click('.tab[data-tab="bulk"]');
    await page.setInputFiles('#bulk-files', [file('receipt-1.jpg', 'image/jpeg'), file('notes.txt', 'text/plain'), file('receipt-2.png')]);
    assert.match(await page.textContent('#bulk-files-list'), /notes\.txt.*not a JPEG, PNG, GIF or PDF file, will be skipped/);
    await page.selectOption('#bulk-data-type', 'receipt');
    await page.click('#bulk-process-btn');
    await settle();
    assert.match(await message(), /2 of 3 files processed/);
    const summary = await page.textContent('#bulk-summary-stats');
    assert.match(summary, /Successfully Processed: 2[\s\S]*Failed: 1[\s\S]*Written to Sheet: 2 \(OCR_Receipts\)/);
    assert.match(summary, /notes\.txt: Skipped: not a JPEG, PNG, GIF or PDF file\./);
    assert.deepEqual(rt.values('OCR_Receipts').slice(1).map(r => r.slice(0, 6)), [
      ['receipt-1.jpg', 'CORNER CAFE', '03/15/2024', '08:42 AM', '4.86', '0.36'],
      ['receipt-2.png', 'GREEN GROCER', '03/16/2024', '17:05', '3.20', '0.00'],
    ]);

    // Structured: invoice fields, then a table saved to its own sheet.
    await page.click('.tab[data-tab="structured"]');
    await page.setInputFiles('#structured-file', file('invoice.pdf', 'application/pdf'));
    await page.click('#structured-extract-btn');
    await settle();
    assert.match(await page.textContent('#structured-data-title'), /Structured Data Found \(4 of 5 fields\)/);
    assert.match(await page.textContent('#structured-data-content'), /Invoice NumberINV-2024-0042[\s\S]*Total\$135\.00[\s\S]*Emailbilling@acme\.example/);
    await page.click('button:text-is("Save Structured Data to Sheet")');
    await settle();
    assert.match(await message(), /Saved to the "OCR_Invoices" sheet, row 2\./);
    await page.click('.data-type-option[data-type="table"]');
    await page.setInputFiles('#structured-file', file('prices.png'));
    await page.click('#structured-extract-btn');
    await settle();
    assert.match(await page.textContent('#structured-data-title'), /Table Found \(3 rows\)/);
    await page.click('button:text-is("Save Structured Data to Sheet")');
    await settle();
    assert.deepEqual(rt.values('OCR Table - prices'), [['Item', 'Qty', 'Price'], ['Widget', 10, 12.5], ['Gadget', 2, 99]]);

    // History lists what happened, newest first.
    await page.click('.tab[data-tab="history"]');
    await settle();
    const history = await page.$$eval('#ocr-history .history-details', els => els.map(e => e.textContent));
    assert.equal(history.length, 5);
    assert.match(history[0], /^prices\.png: \d+ characters \(Table\)$/);

    // Settings: the results sheet name and language apply to the other tabs; bad values are refused.
    await page.click('.tab[data-tab="settings"]');
    await settle();
    await page.fill('#settings-sheet-name', 'Scans');
    await page.selectOption('#settings-language', 'fr');
    await page.click('button:text-is("Save Settings")');
    await settle();
    assert.match(await message(), /Settings saved/);
    assert.equal(await page.inputValue('#bulk-language'), 'fr');
    await page.fill('#settings-max-files', '0');
    await page.click('button:text-is("Save Settings")');
    await settle();
    assert.match(await message(), /from 1 to 20/);
    assert.equal(rt.callFromClient('getOCRExtractSettings').defaultSheetName, 'Scans');
    assert.deepEqual(errors, []);
    assert.deepEqual(serverErrors, []);
  } finally {
    await browser.close();
  }
});

test('files in Google Drive: picked in the picker dialog, checked on the server, collected by the sidebar and extracted', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const NO_ACCESS = 'OCRExtract can only read files you pick or upload. Use Pick files to give it access.';
  const NOT_SET_UP = 'The file picker is not set up yet. The add-on\'s publisher needs to add PICKER_API_KEY and PICKER_APP_ID to the script properties (see PUBLISHING.md).';
  const TOKEN = 'mock-oauth-token'; // what the mock's ScriptApp.getOAuthToken() returns
  const rt = createAddonRuntime(SRC);
  rt.open('FULL');
  const calls = installFakeOcr(rt, TEXTS);
  const addFile = (name, mimeType) => rt.eval(`DriveApp.createFile(Utilities.newBlob('bytes of ${name}', ${JSON.stringify(mimeType)}, ${JSON.stringify(name)})).getId()`);
  const letter = addFile('letter.png', 'image/png');
  const receipt1 = addFile('receipt-1.jpg', 'image/jpeg');
  const receipt2 = addFile('receipt-2.png', 'image/png');
  const notes = addFile('notes.txt', 'text/plain');
  const invoice = addFile('invoice.pdf', 'application/pdf');
  // What Google's picker returns for a file: more fields than the dialog passes on.
  const pickedDoc = (id, name, mimeType) => ({ id, name, mimeType, url: `https://drive.google.com/file/d/${id}/view`, description: 'not sent', sizeBytes: 19, parentId: 'parent-folder', serviceId: 'docs' });
  rt.call('showSidebar');
  const browser = await pw.chromium.launch();
  const dialogs = [];
  try {
    const sidebar = await openUi(browser, rt, rt.lastUi());
    const { page } = sidebar;
    const message = () => page.textContent('#status-message');
    /** Clicks a Pick button and opens the picker dialog the server showed. */
    const openPicker = async (prefix, options) => {
      await page.click(`#${prefix}-pick-btn`);
      await sidebar.settle();
      assert.equal(await page.textContent(`#${prefix}-pick-btn`), 'Waiting for the file picker...');
      assert.ok(await page.isVisible(`#${prefix}-stop-btn`));
      const ui = rt.lastUi();
      assert.equal(ui.file, 'Picker');
      const dialog = await openUi(browser, rt, ui, options);
      dialogs.push(dialog);
      return dialog;
    };
    const pickerShown = dialog => dialog.page.waitForFunction(() => typeof window.__pick === 'function', null, { timeout: 5000 });
    const pick = async (dialog, docs) => {
      await dialog.page.evaluate(d => window.__pick('picked', d), docs);
      await dialog.settle();
    };
    /** The sidebar asks the server every 1.5 seconds; waits until it has the dialog's answer. */
    const collected = async prefix => {
      await page.waitForFunction(id => !document.getElementById(id).disabled, `${prefix}-pick-btn`, { timeout: 6000 });
      await sidebar.settle();
      assert.ok(await page.isHidden(`#${prefix}-stop-btn`));
    };
    const pickerCalls = dialog => dialog.page.evaluate(() => window.__pickerCalls.map(c => c.map(v => (v && typeof v === 'object' ? '[view]' : v))));

    // Not set up yet (no PICKER_API_KEY / PICKER_APP_ID): the dialog says so, Close tells the sidebar.
    await page.selectOption('#single-source', 'drive');
    assert.ok(await page.isHidden('#single-upload-group'));
    await page.click('#single-extract-btn');
    assert.match(await message(), /^Pick an image or PDF from Google Drive first\.$/);
    let dialog = await openPicker('single');
    assert.equal(rt.lastUi().title, 'Pick an image or PDF');
    assert.deepEqual([rt.lastUi().width, rt.lastUi().height], [600, 425]);
    assert.equal(await dialog.page.textContent('#picker-status'), NOT_SET_UP);
    assert.equal(await dialog.page.getAttribute('#picker-status', 'class'), 'error');
    assert.ok(await dialog.page.isHidden('#picker-reopen-btn'));
    assert.deepEqual(await pickerCalls(dialog), [], 'the picker is not loaded without a key and an app ID');
    await dialog.page.click('#picker-close-btn');
    await dialog.settle();
    assert.deepEqual(dialog.calls.map(c => c.name), ['getPickerConfig', 'cancelFilePicker']);
    assert.deepEqual(dialog.host, ['close']);
    assert.deepEqual(dialog.serverErrors, [`getPickerConfig: ${NOT_SET_UP}`]);
    await collected('single');
    assert.equal(await page.textContent('#single-pick-btn'), 'Pick file from Drive');

    // The publisher sets the two script properties. Single file: the picker is built as in Google's
    // sample, the dialog passes on ID, name, type and link only, the server reads the name from Drive.
    rt.state.properties.script.set('PICKER_API_KEY', 'test-picker-key');
    rt.state.properties.script.set('PICKER_APP_ID', '123456789012');
    dialog = await openPicker('single');
    await pickerShown(dialog);
    assert.equal(await dialog.page.textContent('#picker-status'), 'Pick an image or PDF in the picker.');
    assert.match(await dialog.page.textContent('#picker-hint'), /Select one JPEG, PNG, GIF or PDF file/);
    assert.deepEqual(await pickerCalls(dialog), [
      ['gapi.load', 'picker'],
      ['DocsView', 'all'],
      ['view.setMimeTypes', 'image/jpeg,image/png,image/gif,application/pdf'],
      ['view.setIncludeFolders', true],
      ['view.setSelectFolderEnabled', false],
      ['view.setMode', 'list'],
      ['PickerBuilder'],
      ['addView', '[view]'],
      ['enableFeature', 'navHidden'],
      ['hideTitleBar'],
      ['setOAuthToken', TOKEN],
      ['setDeveloperKey', 'test-picker-key'],
      ['setAppId', '123456789012'],
      ['setOrigin', 'https://docs.google.com'],
      ['setSize', 598, 423],
      ['setCallback'],
      ['setVisible', true],
    ]);
    assert.ok(!(await dialog.page.content()).includes(TOKEN), 'the token is not written to the dialog');
    const requestId = await dialog.page.getAttribute('body', 'data-request-id');
    await pick(dialog, [pickedDoc(letter, 'renamed in the picker.png', 'image/png')]);
    assert.deepEqual(dialog.calls.map(c => c.name), ['getPickerConfig', 'savePickedFiles']);
    assert.deepEqual(dialog.calls[1].args, [requestId, 'single', [{ id: letter, name: 'renamed in the picker.png', mimeType: 'image/png', url: `https://drive.google.com/file/d/${letter}/view` }]]);
    assert.deepEqual(dialog.host, ['close']);
    await collected('single');
    assert.equal(await message(), 'Picked letter.png.');
    assert.match(await page.textContent('#single-picked-list'), /letter\.png/);
    await page.click('#single-extract-btn');
    await sidebar.settle();
    assert.match(await message(), /Text extracted from letter\.png/);
    assert.equal(await page.textContent('#single-extracted-text'), 'Dear customer,\n\nYour order <b>#1042</b> has shipped.\n\nKind regards');
    assert.deepEqual(calls.trashed.map(t => t.id), ['ocr-doc-1']);
    await page.click('button:text-is("Save to Sheet")');
    await sidebar.settle();
    assert.equal(rt.values('OCR_Results')[1][0], 'letter.png');

    // Bulk: multi-select up to the per-run limit; the server reads each type from Drive (the text
    // file is refused, though the picker called it a PNG), and a file that became unreadable later
    // is reported by name with the friendly message.
    await page.click('.tab[data-tab="bulk"]');
    await page.selectOption('#bulk-source', 'drive');
    assert.ok(await page.isHidden('#bulk-upload-group'));
    assert.equal(await page.textContent('#bulk-pick-limit'), '10');
    await page.click('#bulk-process-btn');
    assert.match(await message(), /^Pick one or more images or PDFs from Google Drive first\.$/);
    dialog = await openPicker('bulk');
    assert.equal(rt.lastUi().title, 'Pick images and PDFs (up to 10)');
    await pickerShown(dialog);
    assert.equal(await dialog.page.textContent('#picker-status'), 'Pick up to 10 images or PDFs in the picker.');
    const bulkCalls = await pickerCalls(dialog);
    assert.deepEqual(bulkCalls.slice(-4), [['setCallback'], ['enableFeature', 'multiselectEnabled'], ['setMaxItems', 10], ['setVisible', true]]);
    await pick(dialog, [
      pickedDoc(receipt1, 'receipt-1.jpg', 'image/jpeg'),
      pickedDoc(notes, 'notes.png', 'image/png'),
      pickedDoc(receipt2, 'receipt-2.png', 'image/png'),
      pickedDoc(receipt1, 'receipt-1.jpg', 'image/jpeg'),
    ]);
    assert.equal(dialog.calls[1].args[1], 'bulk');
    assert.deepEqual(dialog.host, ['close']);
    await collected('bulk');
    assert.equal(await message(), '2 file(s) picked; 1 problem(s), see the list.');
    const bulkList = await page.textContent('#bulk-picked-list');
    assert.match(bulkList, /receipt-1\.jpg[\s\S]*receipt-2\.png[\s\S]*"notes\.txt" is not a JPEG, PNG, GIF or PDF file/);
    rt.eval(`(function () {
      var real = DriveApp.getFileById;
      DriveApp.getFileById = function (id) {
        if (String(id) === ${JSON.stringify(receipt2)}) throw new Error('No item with the given ID could be found. Or perhaps you do not have permission to access it.');
        return real(id);
      };
    })()`);
    await page.selectOption('#bulk-data-type', 'receipt');
    await page.click('#bulk-process-btn');
    await sidebar.settle();
    assert.match(await message(), /^1 of 2 files processed\.$/);
    const summary = await page.textContent('#bulk-summary-stats');
    assert.match(summary, /Successfully Processed: 1[\s\S]*Failed: 1[\s\S]*Written to Sheet: 1 \(OCR_Receipts\)/);
    assert.ok(summary.includes(`receipt-2.png: ${NO_ACCESS}`), summary);
    assert.deepEqual(rt.values('OCR_Receipts').slice(1).map(r => r.slice(0, 2)), [['receipt-1.jpg', 'CORNER CAFE']]);

    // Structured: pick an invoice and extract its fields; Cancel in the picker keeps the selection,
    // and after "Stop waiting" a late pick is not collected.
    await page.click('.tab[data-tab="structured"]');
    await page.selectOption('#structured-source', 'drive');
    dialog = await openPicker('structured');
    await pickerShown(dialog);
    await pick(dialog, [pickedDoc(invoice, 'invoice.pdf', 'application/pdf')]);
    await collected('structured');
    assert.equal(await message(), 'Picked invoice.pdf.');
    await page.click('#structured-extract-btn');
    await sidebar.settle();
    assert.match(await page.textContent('#structured-data-content'), /Invoice NumberINV-2024-0042/);
    dialog = await openPicker('structured');
    await pickerShown(dialog);
    await dialog.page.evaluate(() => window.__pick('cancel'));
    await dialog.settle();
    assert.deepEqual(dialog.calls.map(c => c.name), ['getPickerConfig', 'cancelFilePicker']);
    assert.deepEqual(dialog.host, ['close']);
    await collected('structured');
    assert.match(await page.textContent('#structured-picked-list'), /invoice\.pdf/);
    dialog = await openPicker('structured');
    await pickerShown(dialog);
    await page.click('#structured-stop-btn');
    assert.equal(await page.textContent('#structured-pick-btn'), 'Pick file from Drive');
    const polls = sidebar.calls.filter(c => c.name === 'getPickedFiles').length;
    await pick(dialog, [pickedDoc(letter, 'letter.png', 'image/png')]);
    await page.waitForTimeout(2000);
    assert.equal(sidebar.calls.filter(c => c.name === 'getPickedFiles').length, polls, 'the sidebar stopped asking');
    assert.doesNotMatch(await page.textContent('#structured-picked-list'), /letter\.png/);

    // Google's api.js cannot be loaded (offline, or blocked by an extension): a plain message.
    await page.click('.tab[data-tab="single"]');
    dialog = await openPicker('single', { apiJs: null });
    assert.match(await dialog.page.textContent('#picker-status'), /^Google's file picker could not be loaded\. Check your internet connection/);
    await dialog.page.click('#picker-close-btn');
    await dialog.settle();
    assert.deepEqual(dialog.calls.map(c => c.name), ['cancelFilePicker']);
    await collected('single');
    assert.match(await page.textContent('#single-picked-list'), /letter\.png/);

    // History names the Drive operations, newest first.
    await page.click('.tab[data-tab="history"]');
    await sidebar.settle();
    const operations = await page.$$eval('#ocr-history .history-operation', els => els.map(e => e.textContent));
    const details = await page.$$eval('#ocr-history .history-details', els => els.map(e => e.textContent));
    assert.deepEqual(operations, ['Text extracted', 'Drive files processed', 'Text extracted']);
    assert.match(details[0], /^invoice\.pdf: \d+ characters \(Invoice\)$/);
    assert.equal(details[1], '1 of 2 Drive files');

    // The token never reaches the sidebar, the log, the properties or a sheet.
    assert.ok(!(await page.content()).includes(TOKEN));
    assert.ok(!JSON.stringify(rt.state.logs).includes(TOKEN));
    assert.ok(![...rt.state.properties.script.values(), ...rt.state.properties.user.values(), ...rt.state.properties.document.values()].some(v => String(v).includes(TOKEN)));
    assert.ok(!JSON.stringify(rt.sheetNames().map(name => rt.values(name))).includes(TOKEN));
    assert.deepEqual(sidebar.errors, []);
    assert.deepEqual(sidebar.serverErrors, []);
    for (const d of dialogs) assert.deepEqual(d.errors, []);
    assert.deepEqual(dialogs.slice(1).flatMap(d => d.serverErrors), []);
  } finally {
    await browser.close();
  }
});
