// Unit tests for OCRExtract, run against the gas-mock Apps Script runtime. The Drive advanced
// service (a permissive recorder in the mock) and DocumentApp are replaced with fakes
// (test/fake-ocr.mjs) that record the conversion and return the "recognized" text of each file.
import { test } from 'node:test';
import assert from 'node:assert/strict';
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
  assert.deepEqual(items.map(i => i.functionName), ['showSidebar', 'showSingleFileDialog', 'showBulkProcessingDialog', 'showFolderProcessingDialog', 'showStructuredDialog', 'showSettings', 'showHelp']);
  for (const [fn, tab] of [['showSidebar', 'single'], ['showBulkProcessingDialog', 'bulk'], ['showFolderProcessingDialog', 'folder'], ['showStructuredDialog', 'structured'], ['showSettings', 'settings']]) {
    rt.call(fn);
    assert.match(rt.lastUi().html, new RegExp(`data-initial-tab="${tab}"`));
    assert.doesNotMatch(rt.lastUi().html, /fonts\.googleapis\.com|<\?/);
  }
  rt.call('showHelp');
  assert.match(rt.lastUi().html, /Why OCRExtract asks for access to your Drive[\s\S]*restricted permission/);
  assert.match(rt.lastUi().html, /A whole Drive folder/);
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
// Files that are already in Google Drive (the owner's feature)
// ---------------------------------------------------------------------------

const plain = v => JSON.parse(JSON.stringify(v));

/** Puts a file in the mock Drive (optionally in a folder); returns its ID. */
function addDriveFile(rt, name, mimeType = 'image/png', content = 'fake image bytes', folderId = null) {
  return rt.eval(`(function () {
    var blob = Utilities.newBlob(${JSON.stringify(content)}, ${JSON.stringify(mimeType)}, ${JSON.stringify(name)});
    return ${folderId ? `DriveApp.getFolderById(${JSON.stringify(folderId)})` : 'DriveApp'}.createFile(blob).getId();
  })()`);
}

const addDriveFolder = (rt, name) => rt.eval(`DriveApp.createFolder(${JSON.stringify(name)}).getId()`);

test('Drive file: extracted by ID or link, checked from its metadata, and the temporary document trashed', () => {
  const { rt, calls } = runtime({ 'scan.png': 'Hello from Drive', 'letter.pdf': 'Dear Sam' });
  const png = addDriveFile(rt, 'scan.png', 'image/png', 'PNG BYTES');
  const pdf = addDriveFile(rt, 'letter.pdf', 'application/pdf', 'PDF BYTES');
  const result = rt.callFromClient('extractTextFromFile', png, { language: 'fr' });
  assert.equal(result.success, true, result.error);
  assert.deepEqual([result.text, result.fileName, result.fileId, result.mimeType, result.characters], ['Hello from Drive', 'scan.png', png, 'image/png', 16]);
  assert.deepEqual(calls.created[0], { id: 'ocr-doc-1', name: 'OCR - scan', mimeType: 'application/vnd.google-apps.document', blobType: 'image/png', blobName: 'scan.png', bytes: 9, options: { ocrLanguage: 'fr' } });
  assert.deepEqual(calls.trashed.map(t => t.id), ['ocr-doc-1']);
  assert.equal(rt.eval(`DriveApp.getFileById(${JSON.stringify(png)}).isTrashed()`), false, 'the original file is untouched');

  const byLink = rt.callFromClient('extractTextFromFile', `https://drive.google.com/file/d/${pdf}/view?usp=sharing`, { dataType: 'general' });
  assert.equal(byLink.text, 'Dear Sam');
  assert.equal(rt.callFromClient('extractTextFromFile', `https://drive.google.com/open?id=${pdf}`, {}).success, true);
  assert.deepEqual(rowsOfHistory(rt).map(h => h.operation), ['EXTRACT', 'EXTRACT', 'EXTRACT']);
});

function rowsOfHistory(rt) {
  return rt.callFromClient('getOCRHistory').history;
}

test('Drive file: friendly errors for a wrong ID, a folder ID, other file types, big and empty files', () => {
  const { rt, calls } = runtime({});
  const folder = addDriveFolder(rt, 'Scans');
  const doc = addDriveFile(rt, 'notes.txt', 'text/plain', 'hello');
  const big = addDriveFile(rt, 'huge.pdf', 'application/pdf', 'x'.repeat(10 * 1024 * 1024 + 1));
  const empty = addDriveFile(rt, 'empty.png', 'image/png', '');
  const error = ref => rt.callFromClient('extractTextFromFile', ref, {}).error;
  assert.match(error(''), /Enter the ID or the link/);
  assert.match(error('not an id!'), /Enter the ID or the link/);
  assert.match(error('0123456789abcdefghijklmnop'), /No file with this ID was found, or you do not have access/);
  assert.match(error(folder), /No file with this ID was found/, 'DriveApp.getFileById refuses a folder ID');
  assert.match(error(doc), /"notes.txt" is not a JPEG, PNG, GIF or PDF file/);
  assert.match(error(big), /"huge.pdf" is larger than 10 MB/);
  assert.match(error(empty), /"empty.png" is empty/);
  assert.equal(calls.created.length, 0, 'nothing was converted');
});

test('Drive file: the legacy Drive API v2 shape is handled, and a project without the Drive service gets an explanation', () => {
  const { rt, calls } = runtime({});
  rt.context.Drive = undefined;
  const png = addDriveFile(rt, 'scan.png');
  assert.match(rt.callFromClient('extractTextFromFile', png, {}).error, /Drive advanced service is not enabled for this script project/);
  assert.match(rt.callFromClient('extractTextFromUpload', upload('scan.png'), {}).error, /Drive advanced service is not enabled/);

  const v2 = runtime({ 'scan.png': 'Hello v2' });
  const id = addDriveFile(v2.rt, 'scan.png');
  installFakeOcrV2(v2);
  const result = v2.rt.callFromClient('extractTextFromFile', id, { language: 'es' });
  assert.equal(result.success, true, result.error);
  assert.deepEqual(v2.calls2.created[0].options, { ocr: true, ocrLanguage: 'es', convert: true });
  assert.equal(v2.calls2.created[0].name, 'OCR - scan');
  assert.deepEqual(v2.calls2.trashed.map(t => t.id), ['ocr-doc-1']);
  void calls;
});

function installFakeOcrV2(context) {
  context.calls2 = installFakeOcr(context.rt, { 'scan.png': 'Hello v2' }, { version: 'v2' });
}

test('Drive bulk: IDs or links, duplicates removed, failures listed, results saved, one history entry', () => {
  const { rt } = runtime({ 'a.png': 'Alpha text', 'b.pdf': 'Beta text', 'c.png': 'Gamma text' });
  const a = addDriveFile(rt, 'a.png');
  const b = addDriveFile(rt, 'b.pdf', 'application/pdf');
  const c = addDriveFile(rt, 'c.png');
  const text = addDriveFile(rt, 'x.txt', 'text/plain', 'plain');
  const refs = `${a}\nhttps://drive.google.com/file/d/${b}/view\n${a}, ${text}\n${c}`;
  const result = rt.callFromClient('bulkExtractText', refs, { writeToSheet: true, dataType: 'general', maxFiles: 10 });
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
  assert.equal(rt.state.emails.length, 0);

  assert.match(rt.callFromClient('bulkExtractText', '', {}).error, /Enter at least one file ID or link/);
  assert.match(rt.callFromClient('bulkExtractText', `${a}\nhello world`, {}).error, /"hello world" is not a Google Drive file ID or link/);
  const limited = rt.callFromClient('bulkExtractText', [a, b, c], { maxFiles: 2 });
  assert.deepEqual([limited.totalProcessed, limited.notProcessed], [2, 1]);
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

test('Drive folder: the supported files directly inside it are processed in name order, up to the limit', () => {
  const { rt } = runtime({ 'b-receipt.png': RECEIPT, 'a-receipt.pdf': RECEIPT.replace('8.37', '9.99'), 'c-receipt.jpg': RECEIPT.replace('8.37', '1.23') });
  const folder = addDriveFolder(rt, 'Receipts 2026');
  addDriveFile(rt, 'b-receipt.png', 'image/png', 'bytes', folder);
  addDriveFile(rt, 'a-receipt.pdf', 'application/pdf', 'bytes', folder);
  addDriveFile(rt, 'c-receipt.jpg', 'image/jpeg', 'bytes', folder);
  addDriveFile(rt, 'readme.txt', 'text/plain', 'ignore me', folder);
  const subfolder = rt.eval(`DriveApp.getFolderById(${JSON.stringify(folder)}).createFolder('old').getId()`);
  addDriveFile(rt, 'deep.png', 'image/png', 'bytes', subfolder);
  const trashed = addDriveFile(rt, 'deleted.png', 'image/png', 'bytes', folder);
  rt.eval(`DriveApp.getFileById(${JSON.stringify(trashed)}).setTrashed(true)`);

  const result = rt.callFromClient('processDriveFolder', `https://drive.google.com/drive/folders/${folder}?usp=sharing`, { writeToSheet: true, dataType: 'receipt', maxFiles: 2 });
  assert.equal(result.success, true, result.error);
  assert.deepEqual([result.folderName, result.totalFilesInFolder, result.moreFilesInFolder, result.totalProcessed, result.notProcessed], ['Receipts 2026', 3, false, 2, 1]);
  assert.deepEqual(result.processedFiles.map(f => f.fileName), ['a-receipt.pdf', 'b-receipt.png'], 'name order; subfolders, other types and trashed files are left out');
  assert.deepEqual(rt.values('OCR_Receipts').slice(1).map(r => [r[0], r[4]]), [['a-receipt.pdf', '9.99'], ['b-receipt.png', '8.37']]);
  assert.match(rowsOfHistory(rt)[0].summary, /Receipts 2026: 2 of 3 files/);
  assert.equal(rowsOfHistory(rt)[0].operation, 'FOLDER');

  const capped = (() => { rt.eval('OCR_LIMITS.maxFolderScan = 2'); return rt.callFromClient('processDriveFolder', folder, { maxFiles: 50 }); })();
  assert.deepEqual([capped.totalFilesInFolder, capped.moreFilesInFolder], [2, true], 'a huge folder is only scanned up to a limit');
});

test('Drive folder: friendly errors for a wrong folder, an empty folder, and a file instead of a folder', () => {
  const { rt } = runtime({});
  const empty = addDriveFolder(rt, 'Empty');
  const only = addDriveFolder(rt, 'Docs only');
  addDriveFile(rt, 'notes.txt', 'text/plain', 'x', only);
  const file = addDriveFile(rt, 'scan.png');
  assert.match(rt.callFromClient('processDriveFolder', '', {}).error, /Enter the ID or the link of a Google Drive folder/);
  assert.match(rt.callFromClient('processDriveFolder', '0123456789abcdefghijklmnop', {}).error, /No folder with this ID was found/);
  assert.match(rt.callFromClient('processDriveFolder', file, {}).error, /No folder with this ID was found/);
  assert.match(rt.callFromClient('processDriveFolder', empty, {}).error, /No supported files found in the folder/);
  assert.match(rt.callFromClient('processDriveFolder', only, {}).error, /No supported files found in the folder/);
});

test('Drive lists: images and PDFs that are not in the trash, newest first; folders by name with the name escaped', () => {
  const { rt } = runtime({});
  const a = addDriveFile(rt, 'old.png', 'image/png', 'bytes');
  const b = addDriveFile(rt, 'new.pdf', 'application/pdf', 'bytes');
  addDriveFile(rt, 'notes.txt', 'text/plain', 'x');
  const gone = addDriveFile(rt, 'gone.png', 'image/png', 'x');
  rt.eval(`DriveApp.getFileById(${JSON.stringify(gone)}).setTrashed(true)`);
  rt.eval(`(function () { var r = DriveApp.getFileById(${JSON.stringify(b)}); r.setDescription('x'); })()`);
  const files = rt.callFromClient('getDriveOCRFiles', 100);
  assert.notEqual(files, null, 'plain data: no Date objects reach google.script.run');
  assert.equal(files.success, true);
  assert.deepEqual(files.files.map(f => f.name).sort(), ['new.pdf', 'old.png']);
  assert.ok(files.files.every(f => typeof f.lastModified === 'string' && typeof f.size === 'number'));
  assert.equal(rt.callFromClient('getDriveOCRFiles', 1).files.length, 1);
  void a;

  addDriveFolder(rt, 'Receipts');
  addDriveFolder(rt, "Bob's scans");
  rt.eval('globalThis.__queries = []; (function () { var real = DriveApp.searchFolders.bind(DriveApp); DriveApp.searchFolders = function (q) { globalThis.__queries.push(q); return real(q); }; })()');
  const all = rt.callFromClient('getDriveFolders', '', 100);
  assert.deepEqual([all.success, all.folders.map(f => f.name), all.truncated], [true, ['Bob\'s scans', 'Receipts'], false]);
  const found = rt.callFromClient('getDriveFolders', "Bob's", 100);
  assert.equal(found.success, true);
  assert.deepEqual(plain(rt.eval('globalThis.__queries')), ["title contains 'Bob\\'s' and trashed = false"]);
  assert.equal(rt.callFromClient('getDriveFolders', '', 1).truncated, true);
});
