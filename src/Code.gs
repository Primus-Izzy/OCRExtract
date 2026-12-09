/**
 * OCRExtract - Google Sheets OCR Text Extraction Add-on
 * Author: Isreal Oyarinde
 * 
 * A comprehensive OCR solution that allows users to:
 * - Extract text from images and PDFs using Google Drive's built-in OCR
 * - Process single files or bulk operations
 * - Import extracted text directly into Google Sheets
 * - Extract structured data from documents (invoices, receipts)
 * - Schedule automated OCR processing for new files
 * - Manage OCR history and results
 */

/*
 * Version 1.2.0 note. Files can come from your computer (uploaded from the sidebar) or from
 * Google Drive, chosen with Google's file picker. OCRExtract asks only for the drive.file scope:
 * it can open the files the user picks and the files it creates itself (the converted Google
 * Docs), nothing else, so it cannot list or search Drive or read the files inside a folder. The
 * picker needs two script properties, set once by the publisher: PICKER_API_KEY and PICKER_APP_ID
 * (see getPickerConfig). "Schedule automated OCR processing for new files" in the list above is
 * not implemented: nothing runs unless you start it from the sidebar.
 */

/** Image and PDF types Google Drive can convert to text. */
const OCR_SUPPORTED_TYPES = {
  'image/jpeg': 'JPEG image',
  'image/png': 'PNG image',
  'image/gif': 'GIF image',
  'application/pdf': 'PDF',
};
const OCR_LIMITS = {
  maxFileBytes: 10 * 1024 * 1024,
  maxCellChars: 49000,
  maxFilesPerBatch: 20,
  batchTimeMs: 4.5 * 60 * 1000, // stay inside the 6-minute execution limit
  historyEntries: 30,
  historyBytes: 8000,
  pickSeconds: 600, // how long picked files wait in the user's cache for the sidebar
};
/** A Drive file ID as Google's file picker returns it. */
const OCR_FILE_ID = /^[A-Za-z0-9_-]{10,}$/;
/** With drive.file, Drive refuses every file that was not picked or created by the add-on. */
const OCR_NO_ACCESS = 'OCRExtract can only read files you pick or upload. Use Pick files to give it access.';
const OCR_PICK_NO_ACCESS = 'OCRExtract could not open a file you picked. Pick it again; if this happens for every file, the add-on\'s publisher needs to check the PICKER_APP_ID script property (see PUBLISHING.md).';
const OCR_PICKER_NOT_SET_UP = 'The file picker is not set up yet. The add-on\'s publisher needs to add PICKER_API_KEY and PICKER_APP_ID to the script properties (see PUBLISHING.md).';
/** The picker dialog. As in Google's Apps Script sample, the picker fills it minus 2 pixels for the border. */
const OCR_PICKER_DIALOG = { width: 600, height: 425 };
const OCR_RESULT_HEADERS = ['File Name', 'Extracted Text', 'Characters', 'Extracted At', 'Google Doc'];
/** Fields detected for each document type, and the sheet they are saved to. */
const OCR_DOCUMENT_TYPES = {
  general: { label: 'General text', sheet: null, fields: [] },
  invoice: { label: 'Invoice', sheet: 'OCR_Invoices', fields: ['Invoice Number', 'Invoice Date', 'Due Date', 'Total', 'Email'] },
  receipt: { label: 'Receipt', sheet: 'OCR_Receipts', fields: ['Merchant', 'Date', 'Time', 'Total', 'Tax'] },
  business_card: { label: 'Business card', sheet: 'OCR_Business_Cards', fields: ['Name', 'Email', 'Phone', 'Website'] },
  table: { label: 'Table', sheet: null, fields: [] },
};
/** Language hints for Google's OCR (ISO 639-1); empty lets Google detect the language. */
const OCR_LANGUAGES = ['', 'en', 'es', 'fr', 'de', 'it', 'pt', 'nl', 'sv', 'da', 'no', 'fi', 'pl', 'cs', 'ro', 'hu', 'el', 'tr', 'ru', 'uk', 'ar', 'he', 'hi', 'id', 'vi', 'th', 'ja', 'ko', 'zh'];
const OCR_DEFAULT_SETTINGS = {
  maxFilesPerBatch: 10,
  cleanTextByDefault: true,
  autoWriteToSheet: true,
  defaultSheetName: 'OCR_Results',
  defaultDataType: 'general',
  ocrLanguage: '',
  keepDocument: false,
};

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('📱 Open OCR Center', 'showSidebar')
    .addSeparator()
    .addItem('🔍 Extract from Single File', 'showSingleFileDialog')
    .addItem('📋 Bulk OCR Processing', 'showBulkProcessingDialog')
    .addItem('🧾 Structured Data', 'showStructuredDialog')
    .addSeparator()
    .addItem('⚙️ Settings', 'showSettings')
    .addItem('❓ Help', 'showHelp')
    .addToUi();
}

function showSidebar() {
  openSidebarOnTab_('single');
}

function showSingleFileDialog() {
  openSidebarOnTab_('single');
}

function showBulkProcessingDialog() {
  openSidebarOnTab_('bulk');
}

function showStructuredDialog() {
  openSidebarOnTab_('structured');
}

function showSettings() {
  openSidebarOnTab_('settings');
}

function openSidebarOnTab_(tab) {
  const template = HtmlService.createTemplateFromFile('Sidebar');
  template.initialTab = tab;
  SpreadsheetApp.getUi().showSidebar(template.evaluate().setTitle('OCRExtract'));
}

function showHelp() {
  const html = HtmlService.createTemplateFromFile('Help').evaluate().setWidth(560).setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'OCRExtract Help');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ---------------------------------------------------------------------------
// OCR
// ---------------------------------------------------------------------------

/**
 * Extracts the text of an image or PDF uploaded from the sidebar, using Google Drive's OCR.
 * @param {{name: string, mimeType: string, data: string}} upload the file, base64-encoded
 * @param {{cleanText?: boolean, language?: string, dataType?: string, keepDocument?: boolean,
 *     writeToSheet?: boolean}} options
 */
function extractTextFromUpload(upload, options) {
  try {
    const file = readUpload_(upload);
    return extractFromBlob_(file.blob, file.name, file.mimeType, options || {});
  } catch (error) {
    console.error('Error extracting text:', error);
    return { success: false, error: friendlyError_(error) };
  }
}

/**
 * Extracts the text of an image or PDF in Google Drive that the user picked with the file picker.
 * @param {string} fileId the Drive file ID
 * @param {{cleanText?: boolean, language?: string, dataType?: string, keepDocument?: boolean,
 *     writeToSheet?: boolean}} options
 */
function extractTextFromFile(fileId, options) {
  try {
    return extractDriveFile_(fileId, options || {});
  } catch (error) {
    console.error('Error extracting text from a Drive file:', error);
    return { success: false, error: friendlyError_(error) };
  }
}

function extractDriveFile_(fileId, options) {
  const file = readDriveFile_(fileId);
  const result = extractFromBlob_(file.blob, file.name, file.mimeType, options);
  result.fileId = file.id;
  return result;
}

/**
 * The shared part of every extraction: OCR, clean-up, field detection, optional saving and history.
 * options.quiet leaves the history to the caller (batches log once).
 */
function extractFromBlob_(blob, fileName, mimeType, options) {
  const settings = getOCRExtractSettings();
  const dataType = OCR_DOCUMENT_TYPES[options.dataType] ? options.dataType : settings.defaultDataType;
  const language = options.language === undefined ? settings.ocrLanguage : requireLanguage_(options.language);
  const keepDocument = options.keepDocument === undefined ? settings.keepDocument : options.keepDocument === true;
  const cleanText = options.cleanText === undefined ? settings.cleanTextByDefault : options.cleanText === true;

  const ocr = ocrBlob_(blob, fileName, language, keepDocument);
  let text = ocr.text;
  if (cleanText) text = cleanExtractedText(text);
  if (!text.trim()) {
    if (!options.quiet) logOCROperation_('EXTRACT', fileName + ': no text found');
    return { success: false, error: 'No text was found in "' + fileName + '". Check that the image is sharp and the text is horizontal, or try another language hint.' };
  }
  const result = {
    success: true,
    fileName: fileName,
    mimeType: mimeType,
    dataType: dataType,
    text: text,
    characters: text.length,
    fields: detectFields_(text, dataType),
    table: dataType === 'table' ? extractTableData(text) : null,
    documentUrl: ocr.documentUrl,
  };
  if (options.writeToSheet) {
    const save = saveExtractionToSheet(result);
    if (save.success) result.saved = save.saved;
    else result.saveError = save.error;
  }
  if (!options.quiet) logOCROperation_('EXTRACT', fileName + ': ' + text.length + ' characters' + (dataType !== 'general' ? ' (' + OCR_DOCUMENT_TYPES[dataType].label + ')' : ''));
  return result;
}

function readUpload_(upload) {
  if (!upload || typeof upload !== 'object' || !upload.data) throw new Error('Choose an image or PDF file first.');
  const name = String(upload.name || 'upload').slice(0, 200);
  const mimeType = String(upload.mimeType || '').toLowerCase().replace('image/jpg', 'image/jpeg');
  if (!OCR_SUPPORTED_TYPES[mimeType]) {
    throw new Error('"' + name + '" is not a JPEG, PNG, GIF or PDF file. Google\'s OCR only reads those formats; convert the file (for example a HEIC photo to JPEG) and try again.');
  }
  const base64 = String(upload.data).replace(/^data:[^,]*,/, '');
  if (base64.length * 3 / 4 > OCR_LIMITS.maxFileBytes * 1.01) throw new Error('"' + name + '" is larger than 10 MB. Use a smaller scan or split the PDF.');
  let bytes;
  try {
    bytes = Utilities.base64Decode(base64);
  } catch (e) {
    throw new Error('"' + name + '" could not be read. Choose the file again.');
  }
  if (!bytes.length) throw new Error('"' + name + '" is empty.');
  return { name: name, mimeType: mimeType, blob: Utilities.newBlob(bytes, mimeType, name) };
}

// ---------------------------------------------------------------------------
// Files in Google Drive, picked with Google's file picker (drive.file)
// ---------------------------------------------------------------------------

function normalizedMime_(mimeType) {
  return String(mimeType || '').toLowerCase().replace('image/jpg', 'image/jpeg');
}

/** A Drive file ID as the picker returns it; links, names and other text are refused. */
function requireFileId_(value) {
  const id = typeof value === 'string' ? value.trim() : '';
  if (!id) throw new Error('Pick an image or PDF from Google Drive first.');
  if (!OCR_FILE_ID.test(id)) throw new Error('"' + id.slice(0, 60) + '" is not a Google Drive file ID. Use Pick files to choose the file.');
  return id;
}

/** The IDs of the picked files, without repeats. */
function fileIdsFrom_(values) {
  if (!Array.isArray(values) || !values.length) throw new Error('Pick at least one image or PDF from Google Drive.');
  const ids = [];
  values.forEach(value => {
    const id = requireFileId_(value);
    if (ids.indexOf(id) < 0) ids.push(id);
  });
  return ids;
}

/** Drive's answer for a file that does not exist or that the add-on may not open. */
function isNoAccessError_(error) {
  return /no item with the given id|not have permission|permission denied|access denied|file not found/i.test(String(error && error.message ? error.message : error));
}

/**
 * Opens a Drive file and checks its type and size from the metadata, without downloading it.
 * With drive.file this only works for files the user picked and files the add-on created.
 */
function openDriveFile_(id) {
  let file;
  try {
    file = DriveApp.getFileById(id);
  } catch (error) {
    if (isNoAccessError_(error)) throw new Error(OCR_NO_ACCESS);
    throw error; // explained once, by friendlyError_, where it is reported
  }
  const name = file.getName();
  const mimeType = normalizedMime_(file.getMimeType());
  if (!OCR_SUPPORTED_TYPES[mimeType]) {
    throw new Error('"' + name + '" is not a JPEG, PNG, GIF or PDF file. Google\'s OCR only reads those formats.');
  }
  const size = file.getSize();
  if (size > OCR_LIMITS.maxFileBytes) throw new Error('"' + name + '" is larger than 10 MB. Use a smaller scan or split the PDF.');
  if (!size) throw new Error('"' + name + '" is empty.');
  return { id: id, name: name, mimeType: mimeType, size: size, url: file.getUrl(), file: file };
}

/** Opens a picked Drive file for OCR: checks its ID, type and size, then downloads it. */
function readDriveFile_(fileId) {
  const file = openDriveFile_(requireFileId_(fileId));
  return { id: file.id, name: file.name, mimeType: file.mimeType, blob: file.file.getBlob() };
}

/**
 * Process several picked Drive files in one run, at most the per-run limit (Max Files per Batch).
 * Stops cleanly before the six-minute limit and says how many files were left.
 * @param {Array<string>} fileIds the Drive file IDs
 * @param {{maxFiles?: number, cleanText?: boolean, language?: string, dataType?: string,
 *     keepDocument?: boolean, writeToSheet?: boolean}} options
 */
function bulkExtractText(fileIds, options) {
  try {
    options = options || {};
    const settings = getOCRExtractSettings();
    const ids = fileIdsFrom_(fileIds);
    const maxFiles = boundedInteger_(options.maxFiles, 1, settings.maxFilesPerBatch, settings.maxFilesPerBatch);
    const result = runBatch_(ids.slice(0, maxFiles), options);
    result.notProcessed += Math.max(0, ids.length - maxFiles);
    logOCROperation_('BULK', result.totalProcessed + ' of ' + (result.totalProcessed + result.totalFailed) + ' Drive files' + (result.stoppedEarly ? ', stopped early' : ''));
    return result;
  } catch (error) {
    console.error('Error in bulk text extraction:', error);
    return { success: false, error: friendlyError_(error) };
  }
}

/** Extracts a list of Drive files one after the other, within the time limit. */
function runBatch_(ids, options) {
  const started = Date.now();
  const fileOptions = Object.assign({}, options, { quiet: true, writeToSheet: false });
  const result = { success: true, processedFiles: [], failedFiles: [], totalProcessed: 0, totalFailed: 0, stoppedEarly: false, remainingFiles: 0, notProcessed: 0, sheets: [] };
  for (let i = 0; i < ids.length; i++) {
    if (Date.now() - started > OCR_LIMITS.batchTimeMs) {
      result.stoppedEarly = true;
      result.remainingFiles = ids.length - i;
      result.notProcessed = result.remainingFiles;
      break;
    }
    try {
      const file = extractDriveFile_(ids[i], fileOptions);
      if (!file.success) {
        result.failedFiles.push({ fileId: ids[i], error: file.error });
        result.totalFailed++;
        continue;
      }
      const entry = { fileId: ids[i], fileName: file.fileName, characters: file.characters, saved: null, saveError: '' };
      if (options.writeToSheet) {
        const save = saveExtractionToSheet(file);
        if (save.success) {
          entry.saved = save.saved;
          if (result.sheets.indexOf(save.saved.sheetName) < 0) result.sheets.push(save.saved.sheetName);
        } else {
          entry.saveError = save.error;
        }
      }
      result.processedFiles.push(entry);
      result.totalProcessed++;
    } catch (error) {
      console.error('Error processing file ' + ids[i] + ':', error);
      result.failedFiles.push({ fileId: ids[i], error: friendlyError_(error) });
      result.totalFailed++;
    }
  }
  return result;
}

function boundedInteger_(value, min, max, fallback) {
  const number = Math.floor(Number(value));
  return isFinite(number) && number >= min ? Math.min(number, max) : fallback;
}

/**
 * Opens Google's file picker in a dialog: 'single' picks one file, 'bulk' several at once, up to
 * the per-run limit (Max Files per Batch). The dialog and the sidebar cannot talk to each other,
 * so the dialog hands the picked files to the server, which keeps them in the user's cache for a
 * few minutes, and the sidebar collects them with getPickedFiles(requestId).
 * @param {string} mode 'single' or 'bulk'
 * @return {{requestId: string, maxFiles: number}}
 */
function showFilePicker(mode) {
  const bulk = mode === 'bulk';
  const maxFiles = bulk ? getOCRExtractSettings().maxFilesPerBatch : 1;
  const requestId = Utilities.getUuid();
  const template = HtmlService.createTemplateFromFile('Picker');
  template.mode = bulk ? 'bulk' : 'single';
  template.requestId = requestId;
  template.maxFiles = maxFiles;
  template.dialogWidth = OCR_PICKER_DIALOG.width;
  template.dialogHeight = OCR_PICKER_DIALOG.height;
  const html = template.evaluate()
    .setWidth(OCR_PICKER_DIALOG.width)
    .setHeight(OCR_PICKER_DIALOG.height)
    .setSandboxMode(HtmlService.SandboxMode.IFRAME);
  SpreadsheetApp.getUi().showModalDialog(html, bulk ? 'Pick images and PDFs (up to ' + maxFiles + ')' : 'Pick an image or PDF');
  return { requestId: requestId, maxFiles: maxFiles };
}

/**
 * What the picker dialog needs: the user's OAuth token (so the picker opens without asking again),
 * the publisher's API key (restricted to the Google Picker API) and the Cloud project number, the
 * app ID that receives access to the picked files. The token is only returned to the dialog; it is
 * never logged or stored.
 * @return {{token: string, apiKey: string, appId: string}}
 */
function getPickerConfig() {
  const properties = PropertiesService.getScriptProperties();
  const apiKey = String(properties.getProperty('PICKER_API_KEY') || '').trim();
  const appId = String(properties.getProperty('PICKER_APP_ID') || '').trim();
  if (!apiKey || !appId) throw new Error(OCR_PICKER_NOT_SET_UP);
  return { token: ScriptApp.getOAuthToken(), apiKey: apiKey, appId: appId };
}

/**
 * Receives the files picked in the dialog ({id, name, mimeType, url} each), checks them and keeps
 * them for the sidebar. Only well-formed IDs are accepted, at most the per-run limit, and the name,
 * type and size are read again from Drive instead of trusting what the browser sent.
 * @param {string} requestId from showFilePicker
 * @param {string} mode 'single' or 'bulk'
 * @param {Array<{id: string, name: string, mimeType: string, url: string}>} files
 * @return {{success: boolean, accepted: number, problems: number}}
 */
function savePickedFiles(requestId, mode, files) {
  const key = pickKey_(requestId);
  const limit = mode === 'bulk' ? getOCRExtractSettings().maxFilesPerBatch : 1;
  const checked = checkPickedFiles_(files, limit);
  CacheService.getUserCache().put(key, JSON.stringify({ status: 'picked', files: checked.files, problems: checked.problems }), OCR_LIMITS.pickSeconds);
  return { success: true, accepted: checked.files.length, problems: checked.problems.length };
}

/** Validates picked files; returns the usable ones (read from Drive) and a message for each problem. */
function checkPickedFiles_(items, limit) {
  if (!Array.isArray(items) || !items.length) throw new Error('No file was picked. Pick an image or PDF and try again.');
  const ids = [];
  items.forEach(item => {
    const id = item && typeof item === 'object' ? item.id : null;
    if (typeof id !== 'string' || !OCR_FILE_ID.test(id)) throw new Error('The file picker sent an invalid file ID. Pick the files again.');
    if (ids.indexOf(id) < 0) ids.push(id);
  });
  const problems = [];
  if (ids.length > limit) {
    problems.push(limit === 1
      ? 'Only the first picked file is used.'
      : 'You picked ' + ids.length + ' files; OCRExtract reads at most ' + limit + ' per run, so only the first ' + limit + ' were kept. Change the limit in Settings (up to ' + OCR_LIMITS.maxFilesPerBatch + ').');
  }
  const files = [];
  ids.slice(0, limit).forEach(id => {
    try {
      const file = openDriveFile_(id);
      files.push({ id: id, name: file.name, mimeType: file.mimeType, size: file.size, url: file.url });
    } catch (error) {
      const message = friendlyError_(error);
      problems.push(message === OCR_NO_ACCESS ? OCR_PICK_NO_ACCESS : message);
    }
  });
  return { files: files, problems: problems };
}

/**
 * The outcome of a picker dialog, handed to the sidebar once: {status: 'waiting'} until the user
 * picks or cancels, then {status: 'picked', files, problems} or {status: 'cancelled'}.
 * @param {string} requestId from showFilePicker
 */
function getPickedFiles(requestId) {
  const key = pickKey_(requestId);
  const cache = CacheService.getUserCache();
  const stored = cache.get(key);
  if (!stored) return { status: 'waiting' };
  cache.remove(key);
  let entry = null;
  try {
    entry = JSON.parse(stored);
  } catch (e) {
    entry = null;
  }
  if (!entry || entry.status !== 'picked') return { status: 'cancelled' };
  return { status: 'picked', files: Array.isArray(entry.files) ? entry.files : [], problems: Array.isArray(entry.problems) ? entry.problems : [] };
}

/** The picker dialog was closed without picking anything: lets the sidebar stop waiting. */
function cancelFilePicker(requestId) {
  const key = pickKey_(requestId);
  const cache = CacheService.getUserCache();
  if (!cache.get(key)) cache.put(key, JSON.stringify({ status: 'cancelled' }), OCR_LIMITS.pickSeconds);
  return { success: true };
}

function pickKey_(requestId) {
  if (typeof requestId !== 'string' || !/^[A-Za-z0-9-]{8,64}$/.test(requestId)) {
    throw new Error('This file picker is no longer valid. Close it and click Pick files again.');
  }
  return 'OCR_pick_' + requestId;
}

/**
 * Converts a file to a Google Doc with Drive's OCR, reads its text with DocumentApp and trashes the
 * document unless it should be kept.
 *
 * OCR happens inside Drive's import conversion: the file is uploaded through the Drive advanced
 * service with the target type Google Docs. (DriveApp.createFile(name, blob, mimeType) cannot do
 * this: it performs no conversion.) Drive API v3 (Files.create) is used; the legacy v2 shape
 * (Files.insert with ocr and convert) is handled for projects that enabled that version instead.
 * The temporary document is trashed in a finally block, so it is also removed when reading fails.
 */
function ocrBlob_(blob, fileName, language, keepDocument) {
  if (typeof Drive === 'undefined' || !Drive.Files) {
    throw new Error('The Drive advanced service is not enabled for this script project. Enable it under Services > Drive API, then try again. Without it no OCR can be performed.');
  }
  const title = 'OCR - ' + fileName.replace(/\.[a-z0-9]+$/i, '');
  let created;
  if (typeof Drive.Files.insert === 'function') {
    created = Drive.Files.insert({ title: title, mimeType: MimeType.GOOGLE_DOCS }, blob, language ? { ocr: true, ocrLanguage: language, convert: true } : { ocr: true, convert: true });
  } else {
    created = Drive.Files.create({ name: title, mimeType: MimeType.GOOGLE_DOCS }, blob, language ? { ocrLanguage: language } : {});
  }
  if (!created || !created.id) throw new Error('Google Drive did not convert "' + fileName + '". Try again in a moment.');
  let text;
  try {
    text = DocumentApp.openById(created.id).getBody().getText();
  } finally {
    if (!keepDocument) {
      try {
        DriveApp.getFileById(created.id).setTrashed(true);
      } catch (e) {
        console.error('Could not trash the temporary OCR document ' + created.id + ':', e);
      }
    }
  }
  return { text: String(text || ''), documentUrl: keepDocument ? 'https://docs.google.com/document/d/' + created.id + '/edit' : null };
}

function friendlyError_(error) {
  const message = String(error && error.message ? error.message : error);
  if (/^Google Drive (is busy|could not convert this file because)/.test(message)) return message; // explained already
  // Only Google's own wording counts: file names, which our messages put in quotes (such as
  // "Q3 quota.png" or "corporate-rate-card.png"), must not match.
  const wording = message.replace(/"[^"]*"/g, '""');
  if (/rate limit|quota|limit exceeded|too many times/i.test(wording)) return 'Google Drive is busy (' + message + '). Wait a minute and try again.';
  if (/too large|exceeds/i.test(wording) && /drive|upload|file|request/i.test(wording)) return 'Google Drive could not convert this file because it is too large. Use a smaller scan or fewer PDF pages.';
  return message;
}

/**
 * Clean extracted text: normalizes line breaks and spaces, trims lines and removes runs of blank
 * lines. Words, numbers and the line structure are kept as recognized.
 */
function cleanExtractedText(text) {
  return String(text)
    .replace(/\r\n?/g, '\n')
    .replace(/[​-‍﻿]/g, '')
    .replace(/ /g, ' ')
    .split('\n')
    .map(line => line.replace(/\s+$/, '').replace(/^ +/, ''))
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

// ---------------------------------------------------------------------------
// Structured data
// ---------------------------------------------------------------------------

/** Detected fields as [label, value] pairs (empty values when not found), or null for general text. */
function detectFields_(text, dataType) {
  const type = OCR_DOCUMENT_TYPES[dataType];
  if (!type || !type.fields.length) return null;
  const found = dataType === 'invoice' ? extractInvoiceData(text) : dataType === 'receipt' ? extractReceiptData(text) : extractBusinessCardData(text);
  return type.fields.map(label => [label, found[label] || '']);
}

/** An amount such as $1,250.50, 1.234,56 €, 1 250,50 or 15.00 (thousands groups need a separator). */
const OCR_AMOUNT = '((?:[$€£¥] ?)?-?(?:\\d{1,3}(?:[., \\u00A0]\\d{3})+(?:[.,]\\d{1,2})?|\\d+(?:[.,]\\d{1,2})?)(?: ?[$€£¥])?)';
const OCR_DATE = '(\\d{4}-\\d{1,2}-\\d{1,2}|\\d{1,2}[/.-]\\d{1,2}[/.-]\\d{2,4}|\\d{1,2}\\.?\\s+(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\\.?,?\\s+\\d{4}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\\.?\\s+\\d{1,2},?\\s+\\d{4})';

function lastMatch_(text, source) {
  const regex = new RegExp(source, 'gi');
  let match = null;
  let found = null;
  while ((match = regex.exec(text))) {
    found = match;
    if (match[0] === '') regex.lastIndex++;
  }
  return found;
}

function firstMatch_(text, source) {
  return new RegExp(source, 'i').exec(text);
}

/**
 * Extract invoice data from text: number, invoice date, due date, total (the last "total" that is
 * not a subtotal) and email address.
 */
function extractInvoiceData(text) {
  const data = {};
  const number = firstMatch_(text, '(?:invoice|inv)\\.?\\s*(?:no\\.?|number|num|#)?\\s*[:#]?\\s*([A-Z0-9][A-Z0-9/-]*\\d[A-Z0-9/-]*)');
  if (number) data['Invoice Number'] = number[1];
  const due = firstMatch_(text, '(?:due\\s*date|payment\\s*due|due)\\s*[:\\-]?\\s*' + OCR_DATE);
  if (due) data['Due Date'] = due[1];
  const date = firstMatch_(text, '(?:invoice\\s*date|date\\s*of\\s*issue|issue\\s*date|(?<!due\\s)date)\\s*[:\\-]?\\s*' + OCR_DATE) || firstMatch_(text, OCR_DATE);
  if (date && date[1] !== data['Due Date']) data['Invoice Date'] = date[1];
  const total = lastMatch_(text, '(?<!sub[\\s-]?)(?:grand\\s+)?(?:total|amount|balance)(?:\\s+(?:due|payable|amount))?\\s*(?:\\([^)]*\\))?\\s*[:\\-]?\\s*' + OCR_AMOUNT);
  if (total) data.Total = total[1].trim();
  const email = firstMatch_(text, '([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,})');
  if (email) data.Email = email[1];
  return data;
}

/**
 * Extract receipt data from text: merchant (first line without digits), date, time, total and tax.
 */
function extractReceiptData(text) {
  const data = {};
  const merchant = String(text).split('\n').map(line => line.trim()).filter(line => line && !/\d/.test(line) && line.length <= 60)[0];
  if (merchant) data.Merchant = merchant;
  const date = firstMatch_(text, OCR_DATE);
  if (date) data.Date = date[1];
  const time = firstMatch_(text, '\\b(\\d{1,2}:\\d{2}(?::\\d{2})?(?:\\s?[ap]\\.?m\\.?)?)(?!\\d)');
  if (time) data.Time = time[1];
  const total = lastMatch_(text, '(?<!sub[\\s-]?)(?:grand\\s+)?(?:total|amount\\s+due|balance)\\s*(?:\\([^)]*\\))?\\s*[:\\-]?\\s*' + OCR_AMOUNT);
  if (total) data.Total = total[1].trim();
  const tax = firstMatch_(text, '(?:tax|vat|gst|hst)\\s*(?:\\(?\\s*\\d+(?:[.,]\\d+)?\\s*%\\s*\\)?)?\\s*[:\\-]?\\s*' + OCR_AMOUNT);
  if (tax) data.Tax = tax[1].trim();
  return data;
}

/**
 * Extract business card data from text: name (first line that looks like a name), email, phone
 * and website.
 */
function extractBusinessCardData(text) {
  const data = {};
  const lines = String(text).split('\n').map(line => line.trim()).filter(Boolean);
  const name = lines.filter(line => /^[A-Za-zÀ-ÖØ-öø-ÿ'’.-]+(?:\s+[A-Za-zÀ-ÖØ-öø-ÿ'’.-]+){1,3}$/.test(line) && !/@|www\.|https?:/i.test(line))[0];
  if (name) data.Name = name;
  const email = firstMatch_(text, '([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,})');
  if (email) data.Email = email[1];
  const labelled = firstMatch_(text, '(?:tel|phone|mobile|mob|cell|t|m|p)\\.?\\s*[:.]\\s*(\\+?[\\d()][\\d\\s().-]{6,}\\d)');
  const phone = labelled || firstMatch_(text, '(\\+?\\(?\\d{1,4}\\)?(?:[\\s.-]?\\d{2,4}){2,4})');
  if (phone && phone[1].replace(/\D/g, '').length >= 7) data.Phone = phone[1].trim();
  const website = lines.map(line => firstMatch_(line.replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, ''), '((?:https?://)?(?:www\\.)?[A-Za-z0-9-]+(?:\\.[A-Za-z0-9-]+)*\\.(?:com|org|net|io|co|biz|info|dev|app|ai|uk|de|fr|es|it|nl|ca|au|eu)(?:/[^\\s]*)?)')).filter(Boolean)[0];
  if (website) data.Website = website[1];
  return data;
}

/**
 * Extract table data from text: lines with two or more columns separated by tabs or several
 * spaces become rows.
 */
function extractTableData(text) {
  const rows = String(text).split('\n')
    .map(line => line.replace(/\s+$/, ''))
    .filter(line => /\t| {2,}/.test(line.trim()))
    .map(line => line.trim().split(/\t+| {2,}/).map(cell => cell.trim()).filter(cell => cell !== ''))
    .filter(cells => cells.length > 1);
  if (!rows.length) return null;
  const width = Math.max.apply(null, rows.map(r => r.length));
  return rows.map(r => r.concat(new Array(width - r.length).fill('')));
}

// ---------------------------------------------------------------------------
// Sheets
// ---------------------------------------------------------------------------

/**
 * Write an extraction to the spreadsheet: general text to the results sheet, invoices, receipts
 * and business cards to their own sheet with one column per field, tables to a new sheet.
 * Existing rows are never changed.
 */
function saveExtractionToSheet(extraction) {
  try {
    if (!extraction || typeof extraction !== 'object') throw new Error('Extract text from a file first.');
    const settings = getOCRExtractSettings();
    const dataType = OCR_DOCUMENT_TYPES[extraction.dataType] ? extraction.dataType : 'general';
    const fileName = String(extraction.fileName || 'File');
    const text = String(extraction.text || '');
    if (!text.trim()) throw new Error('There is no text to save.');
    const lock = LockService.getDocumentLock();
    lock.waitLock(10000);
    try {
      let saved;
      if (dataType === 'table') {
        const table = Array.isArray(extraction.table) && extraction.table.length ? extraction.table : extractTableData(text);
        if (!table) throw new Error('No table was found in the text: rows need two or more columns separated by tabs or several spaces.');
        saved = writeTableSheet_(fileName, table);
      } else if (OCR_DOCUMENT_TYPES[dataType].sheet) {
        const type = OCR_DOCUMENT_TYPES[dataType];
        const fields = Array.isArray(extraction.fields) ? extraction.fields : detectFields_(text, dataType);
        const values = type.fields.map(label => {
          const pair = fields.filter(f => f[0] === label)[0];
          return asText_(pair ? pair[1] : '');
        });
        saved = appendRows_(type.sheet, ['File Name'].concat(type.fields, ['Extracted At', 'Extracted Text']), [[asText_(fileName)].concat(values, [new Date(), asText_(cellText_(text))])], type.fields.length + 2);
      } else {
        const sheetName = settings.defaultSheetName;
        saved = appendRows_(sheetName, OCR_RESULT_HEADERS, [[asText_(fileName), asText_(cellText_(text)), text.length, new Date(), extraction.documentUrl ? String(extraction.documentUrl) : '']], 4);
      }
      const message = 'Saved to the "' + saved.sheetName + '" sheet' + (saved.row ? ', row ' + saved.row : '') + '.' + (text.length > OCR_LIMITS.maxCellChars && dataType !== 'table' ? ' The text was longer than a cell can hold and was shortened; keep the Google Doc copy for the full text.' : '');
      return { success: true, saved: saved, message: message };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function cellText_(text) {
  return text.length > OCR_LIMITS.maxCellChars ? text.slice(0, OCR_LIMITS.maxCellChars) + '\n[... shortened: ' + text.length + ' characters in total]' : text;
}

/** Appends rows to a sheet, creating it with headers (and a date column) when needed. */
function appendRows_(sheetName, headers, rows, dateColumn) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    const previous = ss.getActiveSheet();
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#f1f3f4');
    sheet.setFrozenRows(1);
    sheet.getRange(2, dateColumn, sheet.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    const textColumn = headers.indexOf('Extracted Text') + 1;
    if (textColumn) sheet.setColumnWidth(textColumn, 420);
    ss.setActiveSheet(previous); // insertSheet activates the new sheet; keep the user where they were
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  } else if (sheet.getLastColumn() < headers.length && sheet.getRange(1, headers.length).getValue() === '') {
    sheet.getRange(1, headers.length).setValue(headers[headers.length - 1]).setFontWeight('bold'); // sheets made by version 1.0.0 had 4 columns
  }
  const start = sheet.getLastRow() + 1;
  const end = start + rows.length - 1;
  if (end > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), end - sheet.getMaxRows());
  sheet.getRange(start, 1, rows.length, headers.length).setValues(rows);
  return { sheetName: sheet.getName(), row: start };
}

/** Writes a detected table to a new sheet named after the file. */
function writeTableSheet_(fileName, table) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const base = ('OCR Table - ' + fileName.replace(/\.[a-z0-9]+$/i, '')).replace(/[\[\]*?/\\:]/g, ' ').slice(0, 90);
  let name = base;
  for (let n = 2; ss.getSheetByName(name); n++) name = base + ' (' + n + ')';
  const previous = ss.getActiveSheet();
  const sheet = ss.insertSheet(name);
  ss.setActiveSheet(previous);
  const width = table[0].length;
  if (width > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  if (table.length > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), table.length - sheet.getMaxRows());
  sheet.getRange(1, 1, table.length, width).setValues(table.map(row => row.map(tableCell_)));
  return { sheetName: name, row: 1 };
}

/** Table cells keep numbers as numbers, but text that would become a formula stays text. */
function tableCell_(value) {
  const text = String(value);
  if (/^[=@]/.test(text) || (/^[+-]/.test(text) && !/^[+-]?\d+(?:[.,]\d+)?$/.test(text))) return "'" + text;
  return text;
}

// ---------------------------------------------------------------------------
// History and settings
// ---------------------------------------------------------------------------

/**
 * Get OCR processing history (newest first, times in the spreadsheet time zone)
 */
function getOCRHistory() {
  try {
    const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    const history = readHistory_();
    return {
      success: true,
      history: history.slice().reverse().map(entry => ({
        timestamp: formatStamp_(entry.t, timeZone),
        operation: entry.o,
        summary: entry.s,
      })),
    };
  } catch (error) {
    console.error('Error getting OCR history:', error);
    return { success: false, error: error.message };
  }
}

function readHistory_() {
  try {
    const parsed = JSON.parse(PropertiesService.getDocumentProperties().getProperty('OCR_history') || '[]');
    return Array.isArray(parsed) ? parsed.filter(e => e && e.t && e.o) : [];
  } catch (e) {
    return [];
  }
}

/**
 * Log OCR operation for history tracking (kept small: document properties hold up to 9 KB)
 */
function logOCROperation_(operation, summary) {
  try {
    const history = readHistory_();
    history.push({ t: new Date().toISOString(), o: operation, s: String(summary).slice(0, 160) });
    let kept = history.slice(-OCR_LIMITS.historyEntries);
    while (kept.length > 1 && JSON.stringify(kept).length > OCR_LIMITS.historyBytes) kept = kept.slice(1);
    PropertiesService.getDocumentProperties().setProperty('OCR_history', JSON.stringify(kept));
  } catch (error) {
    console.error('Error logging OCR operation:', error);
  }
}

/**
 * Get OCRExtract settings
 */
function getOCRExtractSettings() {
  let stored = {};
  try {
    stored = JSON.parse(PropertiesService.getDocumentProperties().getProperty('OCR_settings') || '{}') || {};
  } catch (error) {
    stored = {};
  }
  const settings = Object.assign({}, OCR_DEFAULT_SETTINGS);
  const max = Number(stored.maxFilesPerBatch);
  if (Number.isInteger(max) && max >= 1 && max <= OCR_LIMITS.maxFilesPerBatch) settings.maxFilesPerBatch = max;
  ['cleanTextByDefault', 'autoWriteToSheet', 'keepDocument'].forEach(key => {
    if (typeof stored[key] === 'boolean') settings[key] = stored[key];
  });
  const sheetName = typeof stored.defaultSheetName === 'string' ? stored.defaultSheetName.trim() : '';
  if (sheetName && sheetName.length <= 100) settings.defaultSheetName = sheetName;
  if (OCR_DOCUMENT_TYPES[stored.defaultDataType]) settings.defaultDataType = stored.defaultDataType;
  if (OCR_LANGUAGES.indexOf(stored.ocrLanguage) >= 0) settings.ocrLanguage = stored.ocrLanguage;
  return settings;
}

/**
 * Save OCRExtract settings
 */
function saveOCRExtractSettings(settings) {
  try {
    settings = settings || {};
    const max = Number(settings.maxFilesPerBatch);
    if (!Number.isInteger(max) || max < 1 || max > OCR_LIMITS.maxFilesPerBatch) return { success: false, error: 'Max files per batch must be a whole number from 1 to ' + OCR_LIMITS.maxFilesPerBatch + '.' };
    const sheetName = String(settings.defaultSheetName || '').trim();
    if (!sheetName) return { success: false, error: 'Enter the name of the sheet for the results.' };
    if (sheetName.length > 100) return { success: false, error: 'The sheet name can be at most 100 characters.' };
    if (!OCR_DOCUMENT_TYPES[settings.defaultDataType]) return { success: false, error: 'Choose a default document type.' };
    const clean = {
      maxFilesPerBatch: max,
      cleanTextByDefault: settings.cleanTextByDefault === true,
      autoWriteToSheet: settings.autoWriteToSheet === true,
      defaultSheetName: sheetName,
      defaultDataType: settings.defaultDataType,
      ocrLanguage: requireLanguage_(settings.ocrLanguage || ''),
      keepDocument: settings.keepDocument === true,
    };
    PropertiesService.getDocumentProperties().setProperty('OCR_settings', JSON.stringify(clean));
    return { success: true, message: 'Settings saved.', settings: clean };
  } catch (error) {
    console.error('Error saving OCR settings:', error);
    return { success: false, error: error.message };
  }
}

function resetOCRExtractSettings() {
  PropertiesService.getDocumentProperties().deleteProperty('OCR_settings');
  return { success: true, message: 'Settings reset to the defaults.', settings: getOCRExtractSettings() };
}

function requireLanguage_(language) {
  const code = String(language || '').trim().toLowerCase();
  if (OCR_LANGUAGES.indexOf(code) < 0) throw new Error('"' + language + '" is not a supported OCR language.');
  return code;
}

function formatStamp_(iso, timeZone) {
  const date = new Date(iso);
  return isNaN(date.getTime()) ? '' : Utilities.formatDate(date, timeZone, 'yyyy-MM-dd HH:mm');
}

/** Forces text from files (which may start with = + - @) to be stored as text, not a formula. */
function asText_(value) {
  const text = String(value === null || value === undefined ? '' : value);
  return text ? "'" + text : '';
}
