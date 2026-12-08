// Browser test of the OCRExtract sidebar's main flows with realistic files: upload one scan and save
// its text, reject an unsupported file, bulk-process receipts into their sheet (skipping a file of
// the wrong type), extract invoice fields and a table, check the history and change settings.
// Google Drive's OCR is the fake from test/fake-ocr.mjs. The generic ui.test.mjs cannot choose files.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright } from '../tools/ui-harness.mjs';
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

async function openUi(browser, rt, ui) {
  const page = await browser.newPage({ viewport: { width: 300, height: 1600 } });
  const errors = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => d.accept());
  let inflight = 0;
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    inflight++;
    try {
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      errors.push(`server: ${name}: ${e.message}`);
      return JSON.stringify({ ok: false, error: e.message });
    } finally {
      inflight--;
    }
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
    window.google = { script: { run: runner(null, null), host: { close: function () {} } } };
  })();</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  const settle = async () => {
    await page.waitForTimeout(200);
    for (let i = 0; i < 200 && inflight > 0; i++) await page.waitForTimeout(50);
    await page.waitForTimeout(300);
  };
  await settle();
  return { page, errors, settle };
}

test('sidebar flows: single file, bulk receipts, structured invoice and table, history, settings', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC);
  rt.open('FULL');
  const calls = installFakeOcr(rt, TEXTS);
  rt.call('showSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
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
  } finally {
    await browser.close();
  }
});

test('sidebar flows for files that are already in Google Drive: pick, paste, bulk, folder and structured', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC);
  rt.open('FULL');
  const calls = installFakeOcr(rt, { ...TEXTS, 'folder-a.jpg': TEXTS['receipt-1.jpg'], 'folder-b.png': TEXTS['receipt-2.png'] });
  const addFile = (name, mimeType, folderId) => rt.eval(`(function () {
    var blob = Utilities.newBlob('bytes of ${name}', ${JSON.stringify(mimeType)}, ${JSON.stringify(name)});
    return ${folderId ? `DriveApp.getFolderById(${JSON.stringify(folderId)})` : 'DriveApp'}.createFile(blob).getId();
  })()`);
  const letter = addFile('letter.png', 'image/png');
  const receipt1 = addFile('receipt-1.jpg', 'image/jpeg');
  const receipt2 = addFile('receipt-2.png', 'image/png');
  const invoice = addFile('invoice.pdf', 'application/pdf');
  addFile('notes.txt', 'text/plain');
  const folder = rt.eval("DriveApp.createFolder('Receipts <2026>').getId()");
  addFile('folder-a.jpg', 'image/jpeg', folder);
  addFile('folder-b.png', 'image/png', folder);
  rt.call('showSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    const message = () => page.textContent('#status-message');

    // Single file: choose Drive, nothing entered, browse, filter, pick, extract, save.
    await page.selectOption('#single-source', 'drive');
    assert.ok(await page.isHidden('#single-upload-group'));
    assert.ok(await page.isVisible('#single-drive-ref'));
    await page.click('#single-extract-btn');
    assert.match(await message(), /Enter a file ID or link, or pick a file from the list/);
    await page.click('#single-drive-group button:text-is("Browse my Drive images and PDFs")');
    await settle();
    assert.equal(await page.locator('#single-drive-list .file-item').count(), 6, 'images and PDFs only, from every folder');
    await page.fill('#single-drive-search', 'LETTER');
    assert.equal(await page.locator('#single-drive-list .file-item').count(), 1);
    await page.click('#single-drive-list .file-item');
    assert.equal(await page.inputValue('#single-drive-ref'), letter);
    await page.click('#single-extract-btn');
    await settle();
    assert.match(await message(), /Text extracted from letter\.png/);
    assert.equal(await page.textContent('#single-extracted-text'), 'Dear customer,\n\nYour order <b>#1042</b> has shipped.\n\nKind regards');
    assert.deepEqual(calls.trashed.map(t => t.id), ['ocr-doc-1']);
    await page.click('button:text-is("Save to Sheet")');
    await settle();
    assert.equal(rt.values('OCR_Results')[1][0], 'letter.png');
    await page.fill('#single-drive-ref', 'hello world');
    await page.click('#single-extract-btn');
    await settle();
    assert.match(await message(), /Enter the ID or the link of an image or PDF in Google Drive/);

    // Bulk: pick two files from the list (a second click removes a file), process them.
    await page.click('.tab[data-tab="bulk"]');
    await page.selectOption('#bulk-source', 'drive');
    assert.ok(await page.isHidden('#bulk-upload-group'));
    await page.click('#bulk-drive-group button:text-is("Browse my Drive images and PDFs")');
    await settle();
    await page.fill('#bulk-drive-search', 'receipt-');
    await page.click('#bulk-drive-list .file-item >> nth=0');
    await page.click('#bulk-drive-list .file-item >> nth=1');
    await page.click('#bulk-drive-list .file-item >> nth=1');
    await page.click('#bulk-drive-list .file-item >> nth=1');
    assert.deepEqual((await page.inputValue('#bulk-drive-ref')).split('\n').sort(), [receipt1, receipt2].sort());
    await page.selectOption('#bulk-data-type', 'receipt');
    await page.click('#bulk-process-btn');
    await settle();
    assert.match(await message(), /2 of 2 files processed/);
    assert.match(await page.textContent('#bulk-summary-stats'), /Successfully Processed: 2[\s\S]*Written to Sheet: 2 \(OCR_Receipts\)[\s\S]*receipt-1\.jpg/);
    assert.equal(rt.values('OCR_Receipts').length, 3);
    assert.ok(await page.isHidden('#bulk-progress'));

    // Folder: browse by name, pick, process.
    await page.click('.tab[data-tab="folder"]');
    await page.click('button:text-is("Process Folder")');
    assert.match(await message(), /Enter a folder ID or link/);
    await page.fill('#folder-search', 'Receipts');
    await page.click('button:text-is("Browse Drive Folders")');
    await settle();
    assert.match(await page.textContent('#drive-folders-list'), /Receipts <2026>/);
    assert.equal(await page.locator('#drive-folders-list b').count(), 0, 'folder names are shown as text');
    await page.click('#drive-folders-list .file-item');
    assert.equal(await page.inputValue('#folder-ref'), folder);
    await page.selectOption('#folder-data-type', 'general');
    await page.click('button:text-is("Process Folder")');
    await settle();
    assert.match(await message(), /2 of 2 files processed/);
    const folderSummary = await page.textContent('#folder-summary-stats');
    assert.match(folderSummary, /Folder: Receipts <2026>[\s\S]*Supported files found: 2[\s\S]*Successfully Processed: 2/);
    assert.equal(rt.values('OCR_Results').length, 4);

    // Structured: an invoice by ID.
    await page.click('.tab[data-tab="structured"]');
    await page.selectOption('#structured-source', 'drive');
    await page.fill('#structured-drive-ref', `https://drive.google.com/file/d/${invoice}/view`);
    await page.click('#structured-extract-btn');
    await settle();
    assert.match(await page.textContent('#structured-data-content'), /Invoice NumberINV-2024-0042/);

    // History names the Drive operations.
    await page.click('.tab[data-tab="history"]');
    await settle();
    const operations = await page.$$eval('#ocr-history .history-operation', els => els.map(e => e.textContent));
    assert.deepEqual(operations.slice(0, 3), ['Text extracted', 'Drive folder processed', 'Drive files processed']);
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});
