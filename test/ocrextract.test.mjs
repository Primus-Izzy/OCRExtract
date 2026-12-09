// Unit tests for OCRExtract, run against the gas-mock Apps Script runtime. The Drive advanced
// service (a permissive recorder in the mock) and DocumentApp are replaced with fakes
// (test/fake-ocr.mjs) that record the conversion and return the "recognized" text of each file.
// The mock Drive lets the add-on open every file; tests that need drive.file behaviour (a file the
// user did not pick) make DriveApp.getFileById refuse those IDs with Drive's access error.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { installFakeOcr } from './fake-ocr.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));

const INVOICE = 'ACME Supplies Ltd\nINVOICE\nInvoice No: INV-2024-0042\nInvoice Date: 03/15/2024\nDue Date: 04/14/2024\nWidgets  10  $12.50\nSubtotal: $125.00\nTax (8%): $10.00\nTotal Due: $1,135.00\nQuestions? billing@acme.example';
const RECEIPT = 'CORNER CAFE\n123 Main St\n03/15/2024 08:42 AM\nLatte 4.50\nMuffin 3.25\nSubtotal 7.75\nTax 0.62\nTOTAL 8.37\nThank you!';
const CARD = 'Jane Q. Smith\nSenior Engineer\nExample Corp\nT: +1 (555) 010-2030\njane.smith@example.com\nwww.example.com';
const TABLE = 'Price list\nItem\tQty\tPrice\nWidget\t10\t12.50\nGadget\t-2\t=SUM(A1)\n';

/** A runtime whose Drive conversion "recognizes" texts[fileName] (or texts(file) when a function). */
function runtime(texts = {}, options = {}) {
  const rt = createAddonRuntime(SRC, options);
  rt.open('FULL');
  return { rt, calls: installFakeOcr(rt, texts) };
}

const upload = (name, mimeType = 'image/png', content = 'fake image bytes') => ({ name, mimeType, data: Buffer.from(content).toString('base64') });
const isDate = v => Object.prototype.toString.call(v) === '[object Date]';

test('the menu builds in AuthMode.NONE, opens the sidebar on the right tab, and Help explains what can be read', () => {
  const rt = createAddonRuntime(SRC);
  const items = rt.open('NONE');
  assert.deepEqual(items.map(i => i.functionName), ['showSidebar', 'showSingleFileDialog', 'showBulkProcessingDialog', 'showStructuredDialog', 'showSettings', 'showHelp']);
  for (const [fn, tab] of [['showSidebar', 'single'], ['showBulkProcessingDialog', 'bulk'], ['showStructuredDialog', 'structured'], ['showSettings', 'settings']]) {
    rt.call(fn);
    assert.match(rt.lastUi().html, new RegExp(`data-initial-tab="${tab}"`));
    assert.doesNotMatch(rt.lastUi().html, /fonts\.googleapis\.com|<\?/);
  }
  assert.doesNotMatch(rt.lastUi().html, /data-tab="folder"|drive-ref|getDriveOCRFiles|Paste a Drive/, 'no folder tab, no Drive list, no field for pasted links or IDs');
  rt.call('showHelp');
  assert.match(rt.lastUi().html, /What OCRExtract can open in your Drive[\s\S]*only gets access to the files you pick/);
  assert.match(rt.lastUi().html, /Files in a Drive folder[\s\S]*open the folder in the picker and select its files/);
  assert.doesNotMatch(rt.lastUi().html, /restricted permission|paste/i);
});

test('OCR converts the upload with Drive v3, reads the Doc with DocumentApp and trashes it', () => {
  const { rt, calls } = runtime({ 'scan.png': 'Hello  \r\nWorld\n\n\n\nSecond paragraph' });
  const result = rt.callFromClient('extractTextFromUpload', upload('scan.png', 'image/png', 'PNG BYTES 123'), { language: 'de', cleanText: true });
  assert.ok(result, 'deliverable to the sidebar');
  assert.equal(result.success, true, result.error);
  assert.deepEqual(calls.created, [{ id: 'ocr-doc-1', name: 'OCR - scan', mimeType: 'application/vnd.google-apps.document', blobType: 'image/png', blobName: 'scan.png', bytes: 13, options: { ocrLanguage: 'de' } }]);
  assert.deepEqual(calls.opened, ['ocr-doc-1']);
  assert.deepEqual(calls.trashed, [{ id: 'ocr-doc-1', trashed: true }]);
  assert.deepEqual([result.text, result.characters, result.fields, result.table, result.documentUrl], ['Hello\nWorld\n\nSecond paragraph', 29, null, null, null]);
  assert.equal(rt.state.created.length, 0, 'no other Drive files are created');

  const kept = rt.callFromClient('extractTextFromUpload', upload('letter.jpg', 'image/jpg'), { keepDocument: true, cleanText: false });
  assert.equal(kept.success, false, 'no text configured for this file');
  const keptDoc = calls.created[1];
  assert.equal(keptDoc.blobType, 'image/jpeg', 'image/jpg is normalized');
  assert.deepEqual(keptDoc.options, {}, 'no language hint by default');
  assert.equal(calls.trashed.length, 1, 'a kept document is not trashed');
});

test('a kept Google Doc is linked; automatic language detection sends no hint', () => {
  const { rt, calls } = runtime({ 'report.pdf': 'Quarterly report' });
  const result = rt.callFromClient('extractTextFromUpload', upload('report.pdf', 'application/pdf'), { keepDocument: true, language: '' });
  assert.equal(result.documentUrl, 'https://docs.google.com/document/d/ocr-doc-1/edit');
  assert.deepEqual(calls.created[0].options, {});
  assert.deepEqual(calls.trashed, []);
});

test('uploads are checked before anything is sent to Drive', () => {
  const { rt, calls } = runtime();
  const error = (file, options) => rt.callFromClient('extractTextFromUpload', file, options).error;
  assert.match(error(null), /Choose an image or PDF file first/);
  assert.match(error({ name: 'x.png', mimeType: 'image/png', data: '' }), /Choose an image or PDF file first/);
  assert.match(error(upload('IMG_0001.HEIC', 'image/heic')), /not a JPEG, PNG, GIF or PDF file[\s\S]*HEIC photo to JPEG/);
  assert.match(error(upload('notes.docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')), /not a JPEG, PNG, GIF or PDF/);
  assert.match(error({ name: 'huge.pdf', mimeType: 'application/pdf', data: 'A'.repeat(14.5 * 1024 * 1024) }), /larger than 10 MB/);
  assert.match(error(upload('scan.png'), { language: 'klingon' }), /not a supported OCR language/);
  assert.equal(calls.created.length, 0);
});

test('failures are explained, and the temporary document is trashed even when reading it fails', () => {
  const { rt, calls } = runtime({ 'blank.png': '   \n  ' });
  assert.match(rt.callFromClient('extractTextFromUpload', upload('blank.png')).error, /No text was found in "blank.png"/);
  assert.deepEqual(calls.trashed.map(t => t.id), ['ocr-doc-1']);
  calls.failOpen = 'Document is missing';
  assert.match(rt.callFromClient('extractTextFromUpload', upload('other.png')).error, /Document is missing/);
  assert.deepEqual(calls.trashed.map(t => t.id), ['ocr-doc-1', 'ocr-doc-2'], 'trashed in finally');
  calls.failOpen = null;
  calls.failCreate = 'User rate limit exceeded';
  assert.match(rt.callFromClient('extractTextFromUpload', upload('third.png')).error, /Google Drive is busy/);
});

test('clean-up keeps words, numbers and line structure', () => {
  const { rt } = runtime();
  const clean = text => rt.call('cleanExtractedText', text);
  assert.equal(clean('I like my iPhone.  \r\nOrder 1O5 shipped on line 12.\n\n\n\nTotal:\t15.00\u00A0EUR\u200B '), 'I like my iPhone.\nOrder 1O5 shipped on line 12.\n\nTotal:\t15.00 EUR');
  assert.equal(clean('  indented\n\n\n\n\nend  '), 'indented\n\nend');
  assert.equal(clean('Item\tQty\nWidget\t10'), 'Item\tQty\nWidget\t10', 'tabs survive for table detection');
});

test('invoice, receipt and business card fields, and tables, are found in typical texts', () => {
  const { rt } = runtime();
  const plain = v => JSON.parse(JSON.stringify(v));
  assert.deepEqual(plain(rt.call('extractInvoiceData', INVOICE)), { 'Invoice Number': 'INV-2024-0042', 'Due Date': '04/14/2024', 'Invoice Date': '03/15/2024', Total: '$1,135.00', Email: 'billing@acme.example' });
  assert.deepEqual(plain(rt.call('extractInvoiceData', 'Rechnung\nInvoice # 2024/118\nDate: 15 Mar 2024\nAmount due 1.234,56 €\nkontakt@firma.de')), { 'Invoice Number': '2024/118', 'Invoice Date': '15 Mar 2024', Total: '1.234,56 €', Email: 'kontakt@firma.de' });
  assert.deepEqual(plain(rt.call('extractInvoiceData', 'INVOICE DATE: none here')), {}, 'a word after "invoice" is not a number');
  assert.deepEqual(plain(rt.call('extractReceiptData', RECEIPT)), { Merchant: 'CORNER CAFE', Date: '03/15/2024', Time: '08:42 AM', Total: '8.37', Tax: '0.62' });
  assert.deepEqual(plain(rt.call('extractBusinessCardData', CARD)), { Name: 'Jane Q. Smith', Email: 'jane.smith@example.com', Phone: '+1 (555) 010-2030', Website: 'www.example.com' });
  assert.deepEqual(plain(rt.call('extractBusinessCardData', 'MARIA GARCIA\nCEO\nmaria@startup.io\nMobile: 0612 345 678\nhttps://startup.io/team')), { Name: 'MARIA GARCIA', Email: 'maria@startup.io', Phone: '0612 345 678', Website: 'https://startup.io/team' });
  assert.deepEqual(plain(rt.call('extractTableData', 'Item      Qty   Amount\nApples    3     4.50\nno columns here')), [['Item', 'Qty', 'Amount'], ['Apples', '3', '4.50']]);
  assert.equal(rt.call('extractTableData', 'just a sentence\nand another'), null);

  const { rt: rt2 } = runtime({ 'inv.png': INVOICE, 'card.png': 'Unreadable smudge' });
  const fields = rt2.callFromClient('extractTextFromUpload', upload('inv.png'), { dataType: 'invoice' }).fields;
  assert.deepEqual(fields, [['Invoice Number', 'INV-2024-0042'], ['Invoice Date', '03/15/2024'], ['Due Date', '04/14/2024'], ['Total', '$1,135.00'], ['Email', 'billing@acme.example']]);
  assert.deepEqual(rt2.callFromClient('extractTextFromUpload', upload('card.png'), { dataType: 'business_card' }).fields, [['Name', 'Unreadable smudge'], ['Email', ''], ['Phone', ''], ['Website', '']]);
});

test('results are appended to the results sheet as text, with dates, links and no formulas', () => {
  const { rt } = runtime({ 'a.png': '=HYPERLINK("http://evil")', 'b.pdf': 'x'.repeat(60000) });
  rt.select('Sheet1!A1');
  const first = rt.callFromClient('extractTextFromUpload', upload('a.png'), { writeToSheet: true, keepDocument: true });
  assert.deepEqual(first.saved, { sheetName: 'OCR_Results', row: 2 });
  const second = rt.callFromClient('extractTextFromUpload', upload('b.pdf', 'application/pdf'), { writeToSheet: true });
  assert.deepEqual(second.saved, { sheetName: 'OCR_Results', row: 3 });
  const values = rt.values('OCR_Results');
  assert.deepEqual(values[0], ['File Name', 'Extracted Text', 'Characters', 'Extracted At', 'Google Doc']);
  assert.deepEqual(values[1].slice(0, 3).concat(values[1][4]), ['a.png', '=HYPERLINK("http://evil")', 25, 'https://docs.google.com/document/d/ocr-doc-1/edit']);
  assert.ok(isDate(values[1][3]));
  assert.deepEqual(rt.formulas('OCR_Results'), [], 'recognized text never becomes a formula');
  assert.match(values[2][1], /^x{49000}\n\[\.\.\. shortened: 60000 characters in total\]$/);
  assert.equal(values[2][2], 60000);
  assert.equal(rt.spreadsheet._activeSheet._name, 'Sheet1', 'the results sheet does not take over');
  const saved = rt.callFromClient('saveExtractionToSheet', { fileName: 'b.pdf', text: 'x'.repeat(60000), dataType: 'general' });
  assert.match(saved.message, /Saved to the "OCR_Results" sheet, row 4\. The text was longer than a cell can hold/);

  // a results sheet made by version 1.0.0 (4 columns) gets the new column header
  const { rt: old } = runtime({ 'c.png': 'Hello' });
  old.setValues('OCR_Results', [['File Name', 'Extracted Text', 'Text Length', 'Extraction Date'], ['old.png', 'Old text', 8, '2024-01-01T00:00:00.000Z']]);
  old.callFromClient('extractTextFromUpload', upload('c.png'), { writeToSheet: true });
  assert.deepEqual(old.values('OCR_Results')[0], ['File Name', 'Extracted Text', 'Text Length', 'Extraction Date', 'Google Doc']);
  assert.deepEqual(old.values('OCR_Results')[1].slice(0, 2), ['old.png', 'Old text'], 'existing rows are kept');
  assert.equal(old.values('OCR_Results')[2][1], 'Hello');
});

test('structured data goes to a sheet per document type, and tables to a new sheet per file', () => {
  const texts = { 'inv.png': INVOICE, 'rec.jpg': RECEIPT, 'card.png': CARD, 'prices.png': TABLE };
  const { rt } = runtime(texts);
  const extract = (name, dataType) => rt.callFromClient('extractTextFromUpload', upload(name), { dataType, cleanText: dataType !== 'table' });
  const invoice = extract('inv.png', 'invoice');
  assert.equal(rt.callFromClient('saveExtractionToSheet', invoice).message, 'Saved to the "OCR_Invoices" sheet, row 2.');
  const invoiceRow = rt.values('OCR_Invoices');
  assert.deepEqual(invoiceRow[0], ['File Name', 'Invoice Number', 'Invoice Date', 'Due Date', 'Total', 'Email', 'Extracted At', 'Extracted Text']);
  assert.deepEqual(invoiceRow[1].slice(0, 6), ['inv.png', 'INV-2024-0042', '03/15/2024', '04/14/2024', '$1,135.00', 'billing@acme.example']);
  assert.ok(isDate(invoiceRow[1][6]));
  assert.equal(invoiceRow[1][7], INVOICE);

  rt.callFromClient('saveExtractionToSheet', extract('rec.jpg', 'receipt'));
  assert.deepEqual(rt.values('OCR_Receipts')[1].slice(0, 6), ['rec.jpg', 'CORNER CAFE', '03/15/2024', '08:42 AM', '8.37', '0.62']);
  rt.callFromClient('saveExtractionToSheet', extract('card.png', 'business_card'));
  assert.deepEqual(rt.values('OCR_Business_Cards')[1].slice(0, 5), ['card.png', 'Jane Q. Smith', 'jane.smith@example.com', '+1 (555) 010-2030', 'www.example.com']);

  const table = extract('prices.png', 'table');
  assert.deepEqual(table.table, [['Item', 'Qty', 'Price'], ['Widget', '10', '12.50'], ['Gadget', '-2', '=SUM(A1)']]);
  assert.equal(rt.callFromClient('saveExtractionToSheet', table).saved.sheetName, 'OCR Table - prices');
  assert.deepEqual(rt.values('OCR Table - prices'), [['Item', 'Qty', 'Price'], ['Widget', 10, 12.5], ['Gadget', -2, '=SUM(A1)']], 'numbers become numbers; formula-like text stays text');
  assert.deepEqual(rt.formulas('OCR Table - prices'), []);
  assert.equal(rt.callFromClient('saveExtractionToSheet', table).saved.sheetName, 'OCR Table - prices (2)');
  assert.match(rt.callFromClient('saveExtractionToSheet', { fileName: 'x.png', text: 'no table', dataType: 'table' }).error, /No table was found/);
  assert.match(rt.callFromClient('saveExtractionToSheet', { fileName: 'x.png', text: '  ', dataType: 'general' }).error, /no text to save/);
  assert.deepEqual(rt.sheetNames(), ['Sheet1', 'OCR_Invoices', 'OCR_Receipts', 'OCR_Business_Cards', 'OCR Table - prices', 'OCR Table - prices (2)']);
});

test('history keeps the latest 30 operations within the 9 KB document property limit', () => {
  const { rt } = runtime(file => `Text of ${file.blobName}`, { timeZone: 'Asia/Kolkata' });
  for (let i = 1; i <= 45; i++) rt.callFromClient('extractTextFromUpload', upload(`Scanned receipt from the downtown store number ${i}.png`));
  const stored = rt.state.properties.document.get('OCR_history');
  assert.ok(stored.length < 9000, `history is ${stored.length} bytes`);
  assert.doesNotMatch(stored, /@example\.com/, 'no email addresses');
  const history = rt.callFromClient('getOCRHistory');
  assert.ok(history.history.length > 10 && history.history.length <= 30);
  assert.match(history.history[0].summary, /number 45\.png: \d+ characters/);
  assert.match(history.history[0].timestamp, /^\d{4}-\d\d-\d\d \d\d:\d\d$/);
  rt.state.properties.document.set('OCR_history', '{not json');
  assert.deepEqual(rt.callFromClient('getOCRHistory'), { success: true, history: [] });
});

test('settings: defaults, values left by version 1.0.0, validation, and their effect', () => {
  const { rt, calls } = runtime({ 'scan.png': 'Hola\n\n\n\nmundo' });
  assert.deepEqual(rt.callFromClient('getOCRExtractSettings'), { maxFilesPerBatch: 10, cleanTextByDefault: true, autoWriteToSheet: true, defaultSheetName: 'OCR_Results', defaultDataType: 'general', ocrLanguage: '', keepDocument: false });
  rt.state.properties.document.set('OCR_settings', JSON.stringify({ maxFilesPerBatch: 50, cleanTextByDefault: false, autoWriteToSheet: true, defaultSheetName: 'Scans', includeStructuredData: true, defaultDataType: 'receipt' }));
  assert.deepEqual(rt.callFromClient('getOCRExtractSettings'), { maxFilesPerBatch: 10, cleanTextByDefault: false, autoWriteToSheet: true, defaultSheetName: 'Scans', defaultDataType: 'receipt', ocrLanguage: '', keepDocument: false });
  const base = { maxFilesPerBatch: 5, defaultSheetName: 'Scans', defaultDataType: 'general', ocrLanguage: 'es', cleanTextByDefault: false, keepDocument: true };
  const error = changes => rt.callFromClient('saveOCRExtractSettings', { ...base, ...changes }).error;
  assert.match(error({ maxFilesPerBatch: 0 }), /from 1 to 20/);
  assert.match(error({ maxFilesPerBatch: 2.5 }), /from 1 to 20/);
  assert.match(error({ defaultSheetName: '  ' }), /name of the sheet/);
  assert.match(error({ defaultDataType: 'passport' }), /document type/);
  assert.match(error({ ocrLanguage: 'xx' }), /not a supported OCR language/);
  assert.equal(rt.callFromClient('saveOCRExtractSettings', base).success, true);
  const result = rt.callFromClient('extractTextFromUpload', upload('scan.png'), { writeToSheet: true });
  assert.deepEqual(calls.created[0].options, { ocrLanguage: 'es' }, 'the default language is used');
  assert.equal(result.text, 'Hola\n\n\n\nmundo', 'clean-up off by default');
  assert.equal(result.saved.sheetName, 'Scans');
  assert.deepEqual(calls.trashed, [], 'keep the document by default');
  assert.equal(rt.callFromClient('resetOCRExtractSettings').settings.defaultSheetName, 'OCR_Results');
});

// ---------------------------------------------------------------------------
// Files in Google Drive, picked with Google's file picker (drive.file)
// ---------------------------------------------------------------------------

const plain = v => JSON.parse(JSON.stringify(v));
const NO_ACCESS = 'OCRExtract can only read files you pick or upload. Use Pick files to give it access.';
const NOT_SET_UP = 'The file picker is not set up yet. The add-on\'s publisher needs to add PICKER_API_KEY and PICKER_APP_ID to the script properties (see PUBLISHING.md).';

/** Puts a file in the mock Drive, standing for a file the user picked; returns its ID. */
function addDriveFile(rt, name, mimeType = 'image/png', content = 'fake image bytes') {
  return rt.eval(`DriveApp.createFile(Utilities.newBlob(${JSON.stringify(content)}, ${JSON.stringify(mimeType)}, ${JSON.stringify(name)})).getId()`);
}

/** drive.file in the mock: DriveApp.getFileById refuses these IDs with Drive's own error. */
function refuseAccess(rt, ...ids) {
  rt.eval(`(function () {
    var refused = ${JSON.stringify(ids)};
    var real = DriveApp.getFileById;
    DriveApp.getFileById = function (id) {
      if (refused.indexOf(String(id)) >= 0) throw new Error('No item with the given ID could be found. Or perhaps you do not have permission to access it.');
      return real(id);
    };
  })()`);
}

/** Records every value the add-on writes to the user cache. */
function recordCachePuts(rt) {
  rt.eval(`(function () {
    var cache = CacheService.getUserCache();
    var put = cache.put;
    globalThis.__cachePuts = [];
    cache.put = function (key, value, seconds) {
      globalThis.__cachePuts.push(String(key) + ' = ' + String(value));
      return put(key, value, seconds);
    };
  })()`);
  return () => plain(rt.eval('globalThis.__cachePuts'));
}

function rowsOfHistory(rt) {
  return rt.callFromClient('getOCRHistory').history;
}

test('Drive file: a picked file is extracted by its ID, checked from its metadata, and the temporary document trashed', () => {
  const { rt, calls } = runtime({ 'scan.png': 'Hello from Drive', 'letter.pdf': 'Dear Sam' });
  const png = addDriveFile(rt, 'scan.png', 'image/png', 'PNG BYTES');
  const pdf = addDriveFile(rt, 'letter.pdf', 'application/pdf', 'PDF BYTES');
  const result = rt.callFromClient('extractTextFromFile', png, { language: 'fr' });
  assert.equal(result.success, true, result.error);
  assert.deepEqual([result.text, result.fileName, result.fileId, result.mimeType, result.characters], ['Hello from Drive', 'scan.png', png, 'image/png', 16]);
  assert.deepEqual(calls.created[0], { id: 'ocr-doc-1', name: 'OCR - scan', mimeType: 'application/vnd.google-apps.document', blobType: 'image/png', blobName: 'scan.png', bytes: 9, options: { ocrLanguage: 'fr' } });
  assert.deepEqual(calls.trashed.map(t => t.id), ['ocr-doc-1']);
  assert.equal(rt.eval(`DriveApp.getFileById(${JSON.stringify(png)}).isTrashed()`), false, 'the original file is untouched');
  assert.equal(rt.callFromClient('extractTextFromFile', pdf, { dataType: 'general' }).text, 'Dear Sam');
  assert.deepEqual(rowsOfHistory(rt).map(h => h.operation), ['EXTRACT', 'EXTRACT']);
});

test('Drive file: a file OCRExtract cannot open gets a friendly message, as do pasted links, other types, big and empty files', () => {
  const { rt, calls } = runtime({ 'secret.png': 'never read' });
  const notPicked = addDriveFile(rt, 'secret.png');
  const doc = addDriveFile(rt, 'notes.txt', 'text/plain', 'hello');
  const big = addDriveFile(rt, 'huge.pdf', 'application/pdf', 'x'.repeat(10 * 1024 * 1024 + 1));
  const empty = addDriveFile(rt, 'empty.png', 'image/png', '');
  const corporate = addDriveFile(rt, 'corporate-rate-card.txt', 'text/plain', 'x');
  const quota = addDriveFile(rt, 'Q3 quota.png', 'image/png', '');
  refuseAccess(rt, notPicked, '0123456789abcdefghijklmnop');
  rt.eval(`(function () {
    var next = DriveApp.getFileById;
    DriveApp.getFileById = function (id) {
      if (String(id) === 'busyFile0123456789') throw new Error('User rate limit exceeded.');
      return next(id);
    };
  })()`);
  const error = ref => rt.callFromClient('extractTextFromFile', ref, {}).error;
  assert.equal(error('busyFile0123456789'), 'Google Drive is busy (User rate limit exceeded.). Wait a minute and try again.', 'explained once');
  assert.equal(error(quota), '"Q3 quota.png" is empty.', 'a quoted file name is not mistaken for a Drive quota error');
  assert.equal(error(notPicked), NO_ACCESS);
  assert.equal(error('0123456789abcdefghijklmnop'), NO_ACCESS);
  assert.match(error(''), /^Pick an image or PDF from Google Drive first\.$/);
  assert.match(error(`https://drive.google.com/file/d/${doc}/view`), /is not a Google Drive file ID\. Use Pick files to choose the file\./, 'pasted links are not accepted');
  assert.match(error(doc), /^"notes.txt" is not a JPEG, PNG, GIF or PDF file/);
  assert.match(error(corporate), /^"corporate-rate-card.txt" is not a JPEG/, 'a file name is not mistaken for a Drive quota error');
  assert.match(error(big), /"huge.pdf" is larger than 10 MB/);
  assert.match(error(empty), /"empty.png" is empty/);
  const bulk = rt.callFromClient('bulkExtractText', [notPicked, doc], {});
  assert.deepEqual(plain(bulk.failedFiles), [{ fileId: notPicked, error: NO_ACCESS }, { fileId: doc, error: '"notes.txt" is not a JPEG, PNG, GIF or PDF file. Google\'s OCR only reads those formats.' }]);
  assert.equal(calls.created.length, 0, 'nothing was converted');
});

test('Drive file: the legacy Drive API v2 shape is handled, and a project without the Drive service gets an explanation', () => {
  const { rt } = runtime({});
  rt.context.Drive = undefined;
  const png = addDriveFile(rt, 'scan.png');
  assert.match(rt.callFromClient('extractTextFromFile', png, {}).error, /Drive advanced service is not enabled for this script project/);
  assert.match(rt.callFromClient('extractTextFromUpload', upload('scan.png'), {}).error, /Drive advanced service is not enabled/);

  const v2 = runtime({ 'scan.png': 'Hello v2' });
  const id = addDriveFile(v2.rt, 'scan.png');
  const calls2 = installFakeOcr(v2.rt, { 'scan.png': 'Hello v2' }, { version: 'v2' });
  const result = v2.rt.callFromClient('extractTextFromFile', id, { language: 'es' });
  assert.equal(result.success, true, result.error);
  assert.deepEqual(calls2.created[0].options, { ocr: true, ocrLanguage: 'es', convert: true });
  assert.equal(calls2.created[0].name, 'OCR - scan');
  assert.deepEqual(calls2.trashed.map(t => t.id), ['ocr-doc-1']);
});

test('Drive bulk: picked IDs, duplicates removed, failures listed, results saved, capped at the per-run limit, one history entry', () => {
  const { rt } = runtime({ 'a.png': 'Alpha text', 'b.pdf': 'Beta text', 'c.png': 'Gamma text' });
  const a = addDriveFile(rt, 'a.png');
  const b = addDriveFile(rt, 'b.pdf', 'application/pdf');
  const c = addDriveFile(rt, 'c.png');
  const text = addDriveFile(rt, 'x.txt', 'text/plain', 'plain');
  const result = rt.callFromClient('bulkExtractText', [a, b, a, text, c], { writeToSheet: true, dataType: 'general', maxFiles: 10 });
  assert.equal(result.success, true, result.error);
  assert.deepEqual([result.totalProcessed, result.totalFailed, result.stoppedEarly, result.notProcessed], [3, 1, false, 0]);
  assert.deepEqual(result.processedFiles.map(f => [f.fileName, f.characters]), [['a.png', 10], ['b.pdf', 9], ['c.png', 10]]);
  assert.deepEqual(plain(result.failedFiles.map(f => [f.fileId, /not a JPEG, PNG, GIF or PDF/.test(f.error)])), [[text, true]]);
  assert.deepEqual(result.sheets, ['OCR_Results']);
  assert.deepEqual(rt.values('OCR_Results').slice(1).map(r => r[0]), ['a.png', 'b.pdf', 'c.png']);
  const history = rowsOfHistory(rt);
  assert.equal(history.length, 1);
  assert.match(history[0].summary, /3 of 4 Drive files/);
  assert.equal(history[0].operation, 'BULK');

  assert.match(rt.callFromClient('bulkExtractText', [], {}).error, /Pick at least one image or PDF from Google Drive/);
  assert.match(rt.callFromClient('bulkExtractText', `${a}\n${b}`, {}).error, /Pick at least one image or PDF/, 'IDs typed as text are not accepted');
  assert.match(rt.callFromClient('bulkExtractText', [a, 'hello world'], {}).error, /"hello world" is not a Google Drive file ID/);
  const limited = rt.callFromClient('bulkExtractText', [a, b, c], { maxFiles: 2 });
  assert.deepEqual([limited.totalProcessed, limited.notProcessed], [2, 1]);
  assert.equal(rt.callFromClient('saveOCRExtractSettings', { maxFilesPerBatch: 2, defaultSheetName: 'OCR_Results', defaultDataType: 'general' }).success, true);
  const capped = rt.callFromClient('bulkExtractText', [a, b, c], { maxFiles: 50 });
  assert.deepEqual([capped.totalProcessed, capped.notProcessed], [2, 1], 'the browser cannot raise the per-run limit');
});

test('Drive bulk: structured types go to their own sheet, and a run stops cleanly before the time limit', () => {
  const { rt } = runtime({ 'inv1.png': INVOICE, 'inv2.png': INVOICE.replace('0042', '0043'), 'inv3.png': INVOICE.replace('0042', '0044') });
  const ids = ['inv1.png', 'inv2.png', 'inv3.png'].map(name => addDriveFile(rt, name));
  rt.eval('(function () { var now = 0; Date.now = function () { now += 150000; return now; }; })()'); // each reading of the clock costs 2.5 minutes
  const result = rt.callFromClient('bulkExtractText', ids, { writeToSheet: true, dataType: 'invoice' });
  assert.deepEqual([result.totalProcessed, result.stoppedEarly, result.remainingFiles, result.notProcessed], [1, true, 2, 2]);
  assert.deepEqual(result.sheets, ['OCR_Invoices']);
  assert.equal(rt.values('OCR_Invoices')[1][1], 'INV-2024-0042');
  assert.match(rowsOfHistory(rt)[0].summary, /1 of 1 Drive files, stopped early/);
});

test('getPickerConfig: a clear error until both script properties are set, then the token, key and app ID; the token is never logged or stored', () => {
  const { rt } = runtime({ 'scan.png': 'Picked text' });
  assert.throws(() => rt.callFromClient('getPickerConfig'), { message: NOT_SET_UP });
  rt.state.properties.script.set('PICKER_API_KEY', 'test-picker-key');
  assert.throws(() => rt.callFromClient('getPickerConfig'), { message: NOT_SET_UP }, 'the app ID is missing');
  rt.state.properties.script.delete('PICKER_API_KEY');
  rt.state.properties.script.set('PICKER_APP_ID', '123456789012');
  assert.throws(() => rt.callFromClient('getPickerConfig'), { message: NOT_SET_UP }, 'the API key is missing');
  rt.state.properties.script.set('PICKER_API_KEY', '  test-picker-key  ');
  assert.deepEqual(rt.callFromClient('getPickerConfig'), { token: 'mock-oauth-token', apiKey: 'test-picker-key', appId: '123456789012' });

  // a whole round (open the picker, pick, collect, extract and save) leaves the token nowhere
  const cachePuts = recordCachePuts(rt);
  const id = addDriveFile(rt, 'scan.png');
  const { requestId } = rt.callFromClient('showFilePicker', 'single');
  rt.callFromClient('getPickerConfig');
  rt.callFromClient('savePickedFiles', requestId, 'single', [{ id, name: 'scan.png', mimeType: 'image/png', url: '' }]);
  assert.equal(rt.callFromClient('getPickedFiles', requestId).files[0].id, id);
  assert.equal(rt.callFromClient('extractTextFromFile', id, { writeToSheet: true }).saved.sheetName, 'OCR_Results');
  const everywhere = JSON.stringify([
    rt.state.logs,
    [...rt.state.properties.script, ...rt.state.properties.user, ...rt.state.properties.document],
    rt.sheetNames().map(name => rt.values(name)),
    cachePuts(),
    rt.state.ui.map(ui => ui.html),
  ]);
  assert.match(everywhere, /Picked text/, 'the round really ran');
  assert.match(everywhere, /OCR_pick_/, 'the picked files went through the cache');
  assert.doesNotMatch(everywhere, /mock-oauth-token/);
});

test('Pick files: the picker dialog opens with its mode and size, and the picked files reach the sidebar once through the user cache', () => {
  const { rt } = runtime();
  const scan = addDriveFile(rt, 'scan.png', 'image/png', 'PNG');
  const single = rt.callFromClient('showFilePicker', 'single');
  assert.match(single.requestId, /^[0-9a-f-]{36}$/i);
  assert.equal(single.maxFiles, 1);
  const dialog = rt.lastUi();
  assert.deepEqual([dialog.type, dialog.file, dialog.title, dialog.width, dialog.height], ['modal', 'Picker', 'Pick an image or PDF', 600, 425]);
  assert.match(dialog.html, new RegExp(`data-mode="single" data-request-id="${single.requestId}" data-max-files="1" data-dialog-width="600" data-dialog-height="425"`));
  assert.match(dialog.html, /<script src="https:\/\/apis\.google\.com\/js\/api\.js" onload="onApiLoad\(\)" onerror="onApiLoadError\(\)">/);
  assert.doesNotMatch(dialog.html, /<\?/);

  assert.deepEqual(rt.callFromClient('getPickedFiles', single.requestId), { status: 'waiting' });
  const saved = rt.callFromClient('savePickedFiles', single.requestId, 'single', [{ id: scan, name: 'scan.png', mimeType: 'image/png', url: 'https://drive.google.com/file/d/x/view' }]);
  assert.deepEqual(saved, { success: true, accepted: 1, problems: 0 });
  assert.deepEqual(rt.callFromClient('getPickedFiles', single.requestId), { status: 'picked', files: [{ id: scan, name: 'scan.png', mimeType: 'image/png', size: 3, url: `https://drive.google.com/file/d/${scan}/view` }], problems: [] });
  assert.deepEqual(rt.callFromClient('getPickedFiles', single.requestId), { status: 'waiting' }, 'handed over only once');

  assert.equal(rt.callFromClient('saveOCRExtractSettings', { maxFilesPerBatch: 4, defaultSheetName: 'OCR_Results', defaultDataType: 'general' }).success, true);
  const bulk = rt.callFromClient('showFilePicker', 'bulk');
  assert.equal(bulk.maxFiles, 4);
  assert.notEqual(bulk.requestId, single.requestId);
  assert.equal(rt.lastUi().title, 'Pick images and PDFs (up to 4)');
  assert.match(rt.lastUi().html, /data-mode="bulk" [^>]*data-max-files="4"/);
  assert.deepEqual(rt.callFromClient('cancelFilePicker', bulk.requestId), { success: true });
  assert.deepEqual(rt.callFromClient('getPickedFiles', bulk.requestId), { status: 'cancelled' });
  for (const bad of ['', 'short', '../../etc/passwd', 'OCR_settings', null]) {
    assert.throws(() => rt.callFromClient('getPickedFiles', bad), /This file picker is no longer valid/);
  }
  assert.equal(rt.state.properties.document.get('OCR_history'), undefined, 'picking is not an OCR operation');
});

test('Pick files: picked files are checked again on the server (valid IDs only, at most the per-run limit, name and type read from Drive)', () => {
  const { rt } = runtime();
  const types = { 'r1.png': 'image/png', 'r2.jpg': 'image/jpeg', 'r3.pdf': 'application/pdf', 'r4.gif': 'image/gif' };
  const ids = Object.entries(types).map(([name, type]) => addDriveFile(rt, name, type, 'bytes'));
  const notes = addDriveFile(rt, 'notes.txt', 'text/plain', 'text');
  const gone = addDriveFile(rt, 'gone.png');
  refuseAccess(rt, gone);
  const { requestId } = rt.callFromClient('showFilePicker', 'bulk');
  const pick = (files, mode = 'bulk') => rt.callFromClient('savePickedFiles', requestId, mode, files);
  const doc = (id, extra = {}) => ({ id, name: 'name from the browser.png', mimeType: 'image/png', url: 'https://example.com/elsewhere', ...extra });

  // A malformed ID rejects the whole pick, and nothing is kept.
  for (const bad of ['short', '../etc/passwd', 'abc def ghij kl', '<img src=x onerror=alert(1)>', 42, null]) {
    assert.throws(() => pick([doc(ids[0]), doc(bad)]), /The file picker sent an invalid file ID/, String(bad));
  }
  assert.throws(() => pick([]), /No file was picked/);
  assert.throws(() => pick('not a list'), /No file was picked/);
  assert.throws(() => rt.callFromClient('savePickedFiles', 'not-a-request!', 'bulk', [doc(ids[0])]), /no longer valid/);
  assert.deepEqual(rt.callFromClient('getPickedFiles', requestId), { status: 'waiting' });

  // Name, type, size and link come from Drive; the type the browser claims is ignored.
  assert.deepEqual(pick([doc(ids[0]), doc(notes), doc(ids[0]), doc(gone), doc(ids[2], { mimeType: 'text/plain' })]), { success: true, accepted: 2, problems: 2 });
  const handed = rt.callFromClient('getPickedFiles', requestId);
  assert.deepEqual(handed.files.map(f => [f.name, f.mimeType, f.url]), [['r1.png', 'image/png', `https://drive.google.com/file/d/${ids[0]}/view`], ['r3.pdf', 'application/pdf', `https://drive.google.com/file/d/${ids[2]}/view`]]);
  assert.deepEqual(handed.problems, [
    '"notes.txt" is not a JPEG, PNG, GIF or PDF file. Google\'s OCR only reads those formats.',
    'OCRExtract could not open a file you picked. Pick it again; if this happens for every file, the add-on\'s publisher needs to check the PICKER_APP_ID script property (see PUBLISHING.md).',
  ]);

  // Too many: capped at Max Files per Batch for a bulk pick, and at one file for a single pick.
  assert.equal(rt.callFromClient('saveOCRExtractSettings', { maxFilesPerBatch: 3, defaultSheetName: 'OCR_Results', defaultDataType: 'general' }).success, true);
  assert.deepEqual(pick(ids.map(id => doc(id))), { success: true, accepted: 3, problems: 1 });
  const capped = rt.callFromClient('getPickedFiles', requestId);
  assert.deepEqual(capped.files.map(f => f.name), ['r1.png', 'r2.jpg', 'r3.pdf']);
  assert.deepEqual(capped.problems, ['You picked 4 files; OCRExtract reads at most 3 per run, so only the first 3 were kept. Change the limit in Settings (up to 20).']);
  pick(ids.map(id => doc(id)), 'single');
  assert.deepEqual(plain(rt.callFromClient('getPickedFiles', requestId)), { status: 'picked', files: [{ id: ids[0], name: 'r1.png', mimeType: 'image/png', size: 5, url: `https://drive.google.com/file/d/${ids[0]}/view` }], problems: ['Only the first picked file is used.'] });
});

test('only drive.file: no whole-Drive call is left in src/, and the OCR conversion keeps the Drive advanced service', () => {
  const wholeDrive = /getRootFolder|\.getFiles\s*\(|\.getFolders\s*\(|searchFiles|searchFolders|getFilesByName|getFilesByType|getFoldersByName|getFolderById|getTrashedFiles|continueFileIterator|continueFolderIterator|Drive\.\w+\.list\b/;
  const files = fs.readdirSync(SRC).filter(f => /\.(gs|js|html)$/.test(f));
  assert.ok(files.includes('Code.gs') && files.includes('Picker.html'));
  for (const f of files) assert.doesNotMatch(fs.readFileSync(path.join(SRC, f), 'utf8'), wholeDrive, f);
  const manifest = JSON.parse(fs.readFileSync(path.join(SRC, 'appsscript.json'), 'utf8'));
  assert.deepEqual(manifest.oauthScopes, [
    'https://www.googleapis.com/auth/spreadsheets.currentonly',
    'https://www.googleapis.com/auth/script.container.ui',
    'https://www.googleapis.com/auth/drive.file',
    'https://www.googleapis.com/auth/documents',
  ]);
  assert.deepEqual(manifest.dependencies.enabledAdvancedServices, [{ userSymbol: 'Drive', serviceId: 'drive', version: 'v3' }]);
});
