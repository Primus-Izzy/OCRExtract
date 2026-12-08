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
    .addItem('🗂️ Process Drive Folder', 'showFolderProcessingDialog')
    .addSeparator()
    .addItem('⚙️ Settings', 'showSettings')
    .addItem('❓ Help', 'showHelp')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('OCRExtract - Text Extraction Center')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showSingleFileDialog() {
  showSidebar();
}

function showBulkProcessingDialog() {
  showSidebar();
}

function showFolderProcessingDialog() {
  showSidebar();
}

function showSettings() {
  showSidebar();
}

function showHelp() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'OCRExtract Help',
    'OCRExtract extracts text from images and PDFs in your Google Drive using\n' +
    'Drive\'s own OCR, via the Drive Advanced Service.\n\n' +
    '• Use "Extract from Single File" for individual files\n' +
    '• Use "Bulk OCR Processing" for multiple files\n' +
    '• Use "Process Drive Folder" to OCR a folder\n' +
    '• Supports JPEG, PNG, GIF and PDF\n\n' +
    'Each file is uploaded to Drive as a temporary Google Doc so Drive can run OCR\n' +
    'on it; the temporary document is deleted immediately afterwards.\n\n' +
    'Requires the Drive API advanced service to be enabled for this script project\n' +
    '(Extensions -> Apps Script -> Services -> Drive API). Without it, extraction\n' +
    'stops with an error rather than returning empty text.\n\n' +
    'OCR accuracy depends on the source image; the language hint can be set in Settings.',
    ui.ButtonSet.OK
  );
}

/**
 * Extract text from a single file using Google Drive OCR
 */
function extractTextFromFile(fileId, options = {}) {
  try {
    const file = DriveApp.getFileById(fileId);
    const fileName = file.getName();
    const mimeType = file.getMimeType();

    if (!isSupportedFileType(mimeType)) {
      return {
        success: false,
        error: `Unsupported file type: ${mimeType}. Supported types: images (JPG, PNG, GIF) and PDFs.`
      };
    }

    const extractedText = ocrFileToText_(file, options.ocrLanguage);

    if (!extractedText || extractedText.trim() === '') {
      return {
        success: false,
        error: 'No text could be extracted from the file. The image may be unclear or contain no text.'
      };
    }
    
    let processedText = extractedText;
    if (options.cleanText) {
      processedText = cleanExtractedText(extractedText);
    }

    // Structured data is returned alongside the text, never in place of it:
    // overwriting processedText with an object made extractedText render as
    // "[object Object]" and left structuredData permanently unset in the UI.
    const structuredData = options.extractStructuredData
      ? extractStructuredData(processedText, options.dataType)
      : null;

    logOCROperation('EXTRACT_SINGLE', {
      fileId: fileId,
      fileName: fileName,
      mimeType: mimeType,
      textLength: processedText.length
    });

    return {
      success: true,
      fileName: fileName,
      fileId: fileId,
      mimeType: mimeType,
      extractedText: processedText,
      structuredData: structuredData,
      originalLength: extractedText.length,
      processedLength: processedText.length
    };
    
  } catch (error) {
    console.error('Error extracting text from file:', error);
    return { success: false, error: error.toString() };
  }
}

const GOOGLE_DOC_MIME = 'application/vnd.google-apps.document';

/**
 * Runs Drive OCR on an image or PDF and returns the recognised text.
 *
 * OCR happens inside Drive's import conversion: the file is uploaded through the
 * Drive Advanced Service with the target mime type set to Google Docs, which runs
 * OCR on images and scanned PDFs. `DriveApp.createFile(name, blob, mimeType)`
 * cannot do this - that signature expects string content and performs no
 * conversion at all.
 *
 * The advanced service must be enabled for this project (Services -> Drive API).
 * Both the v3 (`Files.create`) and legacy v2 (`Files.insert`) shapes are handled
 * because the enabled version differs between projects.
 *
 * The temporary Google Doc is always trashed, including on failure.
 */
function ocrFileToText_(file, ocrLanguage) {
  if (typeof Drive === 'undefined' || !Drive.Files) {
    throw new Error('The Drive Advanced Service is not enabled for this script project. ' +
      'Enable it under Services -> Drive API, then try again. Without it no OCR can be performed.');
  }

  const language = normaliseOcrLanguage_(ocrLanguage || getOCRExtractSettings().ocrLanguage);
  const tempName = `OCRExtract temp - ${file.getName()}`;
  let tempId = null;

  try {
    const blob = file.getBlob();
    let created;

    if (typeof Drive.Files.insert === 'function') {
      // Drive Advanced Service v2
      created = Drive.Files.insert(
        { title: tempName, mimeType: GOOGLE_DOC_MIME },
        blob,
        { ocr: true, ocrLanguage: language, convert: true }
      );
    } else {
      // Drive Advanced Service v3 - converting an image/PDF upload to a Doc runs OCR
      created = Drive.Files.create(
        { name: tempName, mimeType: GOOGLE_DOC_MIME },
        blob,
        { ocrLanguage: language }
      );
    }

    tempId = created && created.id;
    if (!tempId) {
      throw new Error('Drive did not return a converted document for this file, so no text could be extracted.');
    }

    return DocumentApp.openById(tempId).getBody().getText();

  } finally {
    if (tempId) {
      try {
        DriveApp.getFileById(tempId).setTrashed(true);
      } catch (cleanupError) {
        console.error(`OCRExtract: could not remove temporary file ${tempId}:`, cleanupError);
      }
    }
  }
}

/**
 * Drive expects an ISO 639-1 hint. Anything unrecognised is dropped so Drive
 * falls back to auto-detection rather than failing the request.
 */
function normaliseOcrLanguage_(language) {
  const code = String(language || '').trim().toLowerCase().slice(0, 2);
  return /^[a-z]{2}$/.test(code) ? code : 'en';
}

/**
 * Process multiple files for OCR extraction
 */
function bulkExtractText(fileIds, options = {}) {
  try {
    const results = {
      success: true,
      processedFiles: [],
      failedFiles: [],
      totalProcessed: 0,
      totalFailed: 0,
      extractedTexts: []
    };
    
    const maxFiles = options.maxFiles || 20;
    const filesToProcess = fileIds.slice(0, maxFiles);
    const startTime = Date.now();
    const TIME_BUDGET_MS = 4.5 * 60 * 1000; // stay inside the 6-minute execution cap

    for (let i = 0; i < filesToProcess.length; i++) {
      const fileId = filesToProcess[i];

      if (Date.now() - startTime > TIME_BUDGET_MS) {
        results.stoppedEarly = true;
        results.remainingFiles = filesToProcess.length - i;
        break;
      }

      try {
        const result = extractTextFromFile(fileId, options);
        
        if (result.success) {
          results.processedFiles.push({
            fileId: fileId,
            fileName: result.fileName,
            textLength: result.processedLength
          });
          results.extractedTexts.push({
            fileName: result.fileName,
            text: result.extractedText,
            structuredData: result.structuredData || null
          });
          results.totalProcessed++;
        } else {
          results.failedFiles.push({
            fileId: fileId,
            error: result.error
          });
          results.totalFailed++;
        }

      } catch (error) {
        console.error(`Error processing file ${fileId}:`, error);
        results.failedFiles.push({
          fileId: fileId,
          error: error.toString()
        });
        results.totalFailed++;
      }
    }
    
    if (options.writeToSheet && results.extractedTexts.length > 0) {
      const writeResult = writeExtractedTextToSheet(results.extractedTexts, options);
      results.sheetWriteResult = writeResult;
    }
    
    logOCROperation('BULK_EXTRACT', {
      totalFiles: filesToProcess.length,
      processedFiles: results.totalProcessed,
      failedFiles: results.totalFailed,
      stoppedEarly: !!results.stoppedEarly
    });
    
    return results;
    
  } catch (error) {
    console.error('Error in bulk text extraction:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Process all files in a Google Drive folder
 */
function processDriveFolder(folderId, options = {}) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const files = folder.getFiles();
    const supportedFiles = [];
    
    while (files.hasNext()) {
      const file = files.next();

      // getMimeType() reads Drive metadata; getBlob() would download the whole file.
      if (isSupportedFileType(file.getMimeType())) {
        supportedFiles.push(file.getId());
      }
    }
    
    if (supportedFiles.length === 0) {
      return {
        success: false,
        error: 'No supported files found in the folder. Supported types: images (JPG, PNG, GIF) and PDFs.'
      };
    }
    
    const bulkOptions = {
      ...options,
      maxFiles: Math.min(supportedFiles.length, options.maxFiles || 50)
    };
    
    const results = bulkExtractText(supportedFiles, bulkOptions);
    results.folderName = folder.getName();
    results.totalFilesInFolder = supportedFiles.length;
    
    logOCROperation('FOLDER_PROCESS', {
      folderId: folderId,
      folderName: folder.getName(),
      totalFiles: supportedFiles.length,
      processedFiles: results.totalProcessed
    });
    
    return results;
    
  } catch (error) {
    console.error('Error processing Drive folder:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Write extracted text to Google Sheet
 */
function writeExtractedTextToSheet(extractedTexts, options = {}) {
  try {
    const sheet = getOrCreateOCRSheet(options.sheetName || 'OCR_Results');
    
    if (options.clearSheet) {
      sheet.clear();
    }
    
    // A fixed five-column shape: a variable width meant a sheet whose header was
    // written without the structured column later received a fifth value with no
    // header above it.
    const headers = ['File Name', 'Extracted Text', 'Text Length', 'Extraction Date', 'Structured Data'];

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    }

    const startRow = sheet.getLastRow() + 1;
    const timestamp = new Date().toISOString();

    const rows = extractedTexts.map(item => {
      const text = item.text == null ? '' : String(item.text);
      return [
        item.fileName,
        text,
        text.length,
        timestamp,
        item.structuredData ? JSON.stringify(item.structuredData) : ''
      ];
    });

    if (rows.length > 0) {
      sheet.getRange(startRow, 1, rows.length, headers.length).setValues(rows);
      sheet.autoResizeColumns(1, headers.length);
    }
    
    return {
      success: true,
      sheetName: sheet.getName(),
      rowsWritten: rows.length,
      startRow: startRow
    };
    
  } catch (error) {
    console.error('Error writing to sheet:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Extract structured data from text based on document type
 */
function extractStructuredData(text, dataType) {
  try {
    switch (dataType) {
      case 'invoice':
        return extractInvoiceData(text);
      case 'receipt':
        return extractReceiptData(text);
      case 'business_card':
        return extractBusinessCardData(text);
      case 'table':
        return extractTableData(text);
      default:
        return null;
    }
  } catch (error) {
    console.error('Error extracting structured data:', error);
    return null;
  }
}

/**
 * Extract invoice data from text
 */
function extractInvoiceData(text) {
  const invoiceData = {};
  
  const invoiceNumberMatch = text.match(/(?:invoice|inv|bill)\s*#?\s*:?\s*([a-z0-9\-]+)/i);
  if (invoiceNumberMatch) {
    invoiceData.invoiceNumber = invoiceNumberMatch[1];
  }
  
  const dateMatch = text.match(/(?:date|dated)\s*:?\s*(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})/i);
  if (dateMatch) {
    invoiceData.date = dateMatch[1];
  }
  
  const totalMatch = text.match(/(?:total|amount|sum)\s*:?\s*\$?(\d+[\.,]\d{2})/i);
  if (totalMatch) {
    invoiceData.total = totalMatch[1];
  }
  
  const emailMatch = text.match(/([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/);
  if (emailMatch) {
    invoiceData.email = emailMatch[1];
  }
  
  return Object.keys(invoiceData).length > 0 ? invoiceData : null;
}

/**
 * Extract receipt data from text
 */
function extractReceiptData(text) {
  const receiptData = {};
  
  const dateMatch = text.match(/(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})/);
  if (dateMatch) {
    receiptData.date = dateMatch[1];
  }
  
  const timeMatch = text.match(/(\d{1,2}:\d{2}(?:\s*[ap]m)?)/i);
  if (timeMatch) {
    receiptData.time = timeMatch[1];
  }
  
  const totalMatch = text.match(/(?:total|amount)\s*:?\s*\$?(\d+[\.,]\d{2})/i);
  if (totalMatch) {
    receiptData.total = totalMatch[1];
  }
  
  const taxMatch = text.match(/(?:tax|vat)\s*:?\s*\$?(\d+[\.,]\d{2})/i);
  if (taxMatch) {
    receiptData.tax = taxMatch[1];
  }
  
  return Object.keys(receiptData).length > 0 ? receiptData : null;
}

/**
 * Extract business card data from text
 */
function extractBusinessCardData(text) {
  const cardData = {};
  
  const emailMatch = text.match(/([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/);
  if (emailMatch) {
    cardData.email = emailMatch[1];
  }
  
  const phoneMatch = text.match(/(?:\+?1[-.\s]?)?\(?([0-9]{3})\)?[-.\s]?([0-9]{3})[-.\s]?([0-9]{4})/);
  if (phoneMatch) {
    cardData.phone = phoneMatch[0];
  }
  
  const urlMatch = text.match(/((?:https?:\/\/)?(?:www\.)?[a-zA-Z0-9][\w\-]*[a-zA-Z0-9]\.[a-zA-Z]{2,}(?:\.[a-zA-Z]{2,})?)/);
  if (urlMatch) {
    cardData.website = urlMatch[1];
  }
  
  return Object.keys(cardData).length > 0 ? cardData : null;
}

/**
 * Extract table data from text
 */
function extractTableData(text) {
  const lines = text.split('\n').filter(line => line.trim());
  const tableData = [];
  
  for (const line of lines) {
    if (line.includes('\t') || line.split(/\s{2,}/).length > 2) {
      const columns = line.includes('\t') ? line.split('\t') : line.split(/\s{2,}/);
      if (columns.length > 1) {
        tableData.push(columns.map(col => col.trim()).filter(col => col));
      }
    }
  }
  
  return tableData.length > 0 ? tableData : null;
}

/**
 * Clean extracted text by removing excessive whitespace and correcting common OCR errors
 */
function cleanExtractedText(text) {
  let cleaned = text;
  
  cleaned = cleaned.replace(/\s+/g, ' ');
  cleaned = cleaned.replace(/^\s+|\s+$/g, '');
  cleaned = cleaned.replace(/([.!?])\s*([a-z])/g, '$1 $2');
  cleaned = cleaned.replace(/([a-z])([A-Z])/g, '$1 $2');
  cleaned = cleaned.replace(/\b([0-9]+)[oO]([0-9]+)\b/g, '$1$2');
  cleaned = cleaned.replace(/\b[Il1]([a-z])/g, 'I$1');
  cleaned = cleaned.replace(/\b([a-z])[Il1]\b/g, '$1l');
  
  return cleaned;
}

/**
 * Get OCR processing history
 */
function getOCRHistory() {
  try {
    const historyData = PropertiesService.getDocumentProperties().getProperty('OCR_history');
    const history = historyData ? JSON.parse(historyData) : [];
    
    return {
      success: true,
      history: history.slice(-50).reverse()
    };
    
  } catch (error) {
    console.error('Error getting OCR history:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Get user's Drive files that are suitable for OCR
 */
function getDriveOCRFiles(maxFiles = 100) {
  try {
    const files = [];
    const supportedTypes = ['image/jpeg', 'image/png', 'image/gif', 'application/pdf'];
    
    supportedTypes.forEach(mimeType => {
      const fileIterator = DriveApp.searchFiles(`mimeType='${mimeType}'`);
      let count = 0;
      
      while (fileIterator.hasNext() && count < maxFiles / supportedTypes.length) {
        const file = fileIterator.next();
        files.push({
          id: file.getId(),
          name: file.getName(),
          mimeType: file.getMimeType(),
          size: file.getSize(),
          lastModified: file.getLastUpdated().toISOString(),
          url: file.getUrl()
        });
        count++;
      }
    });
    
    files.sort((a, b) => new Date(b.lastModified) - new Date(a.lastModified));
    
    return {
      success: true,
      files: files.slice(0, maxFiles),
      totalFound: files.length
    };
    
  } catch (error) {
    console.error('Error getting Drive OCR files:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Get Drive folders, optionally filtered by name.
 *
 * Bounded on purpose: walking every folder in a Drive account exhausts the
 * execution time limit long before the list is useful.
 */
function getDriveFolders(nameQuery, maxFolders) {
  try {
    const limit = Math.min(Math.max(parseInt(maxFolders, 10) || 100, 1), 200);
    const term = String(nameQuery || '').trim();

    const folderIterator = term
      ? DriveApp.searchFolders(`title contains '${term.replace(/['\\]/g, '\\$&')}' and trashed = false`)
      : DriveApp.getFolders();

    const folders = [];
    while (folderIterator.hasNext() && folders.length < limit) {
      const folder = folderIterator.next();
      folders.push({
        id: folder.getId(),
        name: folder.getName(),
        url: folder.getUrl()
      });
    }

    const truncated = folderIterator.hasNext();
    folders.sort((a, b) => a.name.localeCompare(b.name));

    return {
      success: true,
      folders: folders,
      truncated: truncated,
      limit: limit,
      searchTerm: term
    };

  } catch (error) {
    console.error('Error getting Drive folders:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Check if file type is supported for OCR
 */
function isSupportedFileType(mimeType) {
  const supportedTypes = [
    'image/jpeg',
    'image/jpg', 
    'image/png',
    'image/gif',
    'application/pdf'
  ];
  
  return supportedTypes.includes(mimeType.toLowerCase());
}

/**
 * Get or create OCR results sheet
 */
function getOrCreateOCRSheet(sheetName = 'OCR_Results') {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }
  
  return sheet;
}

/**
 * Log OCR operation for history tracking
 */
function logOCROperation(operation, details) {
  try {
    const historyData = PropertiesService.getDocumentProperties().getProperty('OCR_history');
    const history = historyData ? JSON.parse(historyData) : [];
    
    const logEntry = {
      timestamp: new Date().toISOString(),
      operation: operation,
      user: Session.getActiveUser().getEmail(),
      details: details
    };
    
    history.push(logEntry);
    
    if (history.length > 100) {
      history.splice(0, history.length - 100);
    }
    
    PropertiesService.getDocumentProperties().setProperty('OCR_history', JSON.stringify(history));
    
  } catch (error) {
    console.error('Error logging OCR operation:', error);
  }
}

/**
 * Get OCRExtract settings
 */
function getOCRExtractSettings() {
  try {
    const defaultSettings = {
      maxFilesPerBatch: 20,
      cleanTextByDefault: true,
      autoWriteToSheet: true,
      defaultSheetName: 'OCR_Results',
      includeStructuredData: false,
      defaultDataType: 'general',
      ocrLanguage: 'en'
    };
    
    const settingsData = PropertiesService.getDocumentProperties().getProperty('OCR_settings');
    const userSettings = settingsData ? JSON.parse(settingsData) : {};
    
    return { ...defaultSettings, ...userSettings };
  } catch (error) {
    console.error('Error getting OCR settings:', error);
    return {
      maxFilesPerBatch: 20,
      cleanTextByDefault: true,
      autoWriteToSheet: true,
      defaultSheetName: 'OCR_Results',
      includeStructuredData: false,
      defaultDataType: 'general',
      ocrLanguage: 'en'
    };
  }
}

/**
 * Save OCRExtract settings
 */
function saveOCRExtractSettings(settings) {
  try {
    PropertiesService.getDocumentProperties().setProperty('OCR_settings', JSON.stringify(settings));
    return { success: true, message: 'Settings saved successfully' };
  } catch (error) {
    console.error('Error saving OCR settings:', error);
    return { success: false, error: error.toString() };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getCurrentSheetInfo() {
  const sheet = SpreadsheetApp.getActiveSheet();
  return {
    name: sheet.getName(),
    maxRows: sheet.getMaxRows(),
    maxColumns: sheet.getMaxColumns(),
    dataRange: sheet.getDataRange().getA1Notation()
  };
}