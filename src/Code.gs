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
  ui.createMenu('👁️ OCRExtract')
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
    'OCRExtract helps you extract text from images and PDFs using Google Drive\'s OCR.\n\n' +
    '• Use "Extract from Single File" for individual files\n' +
    '• Use "Bulk OCR Processing" for multiple files\n' +
    '• Use "Process Drive Folder" to OCR entire folders\n' +
    '• Supports images (JPG, PNG, GIF) and PDF files\n\n' +
    'Click "Open OCR Center" to get started!',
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
    const mimeType = file.getBlob().getContentType();
    
    if (!isSupportedFileType(mimeType)) {
      return {
        success: false,
        error: `Unsupported file type: ${mimeType}. Supported types: images (JPG, PNG, GIF) and PDFs.`
      };
    }
    
    let extractedText = '';
    
    if (mimeType === 'application/pdf') {
      extractedText = extractTextFromPDF(file);
    } else if (mimeType.startsWith('image/')) {
      extractedText = extractTextFromImage(file);
    }
    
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
    
    if (options.extractStructuredData) {
      const structuredData = extractStructuredData(processedText, options.dataType);
      if (structuredData) {
        processedText = structuredData;
      }
    }
    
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
      originalLength: extractedText.length,
      processedLength: processedText.length
    };
    
  } catch (error) {
    console.error('Error extracting text from file:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Extract text from image using Google Drive OCR
 */
function extractTextFromImage(file) {
  try {
    const blob = file.getBlob();
    const tempDoc = DriveApp.createFile(`temp_ocr_${Date.now()}`, blob, 'application/vnd.google-apps.document');
    
    Utilities.sleep(3000);
    
    const docFile = DriveApp.getFileById(tempDoc.getId());
    const doc = DocumentApp.openById(tempDoc.getId());
    const text = doc.getBody().getText();
    
    DriveApp.getFileById(tempDoc.getId()).setTrashed(true);
    
    return text;
    
  } catch (error) {
    console.error('Error extracting text from image:', error);
    return '';
  }
}

/**
 * Extract text from PDF using Google Drive OCR
 */
function extractTextFromPDF(file) {
  try {
    const blob = file.getBlob();
    const tempDoc = DriveApp.createFile(`temp_ocr_pdf_${Date.now()}`, blob, 'application/vnd.google-apps.document');
    
    Utilities.sleep(5000);
    
    const doc = DocumentApp.openById(tempDoc.getId());
    const text = doc.getBody().getText();
    
    DriveApp.getFileById(tempDoc.getId()).setTrashed(true);
    
    return text;
    
  } catch (error) {
    console.error('Error extracting text from PDF:', error);
    return '';
  }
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
    
    for (let i = 0; i < filesToProcess.length; i++) {
      const fileId = filesToProcess[i];
      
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
            text: result.extractedText
          });
          results.totalProcessed++;
        } else {
          results.failedFiles.push({
            fileId: fileId,
            error: result.error
          });
          results.totalFailed++;
        }
        
        if (i > 0 && i % 3 === 0) {
          Utilities.sleep(2000);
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
      failedFiles: results.totalFailed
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
      const mimeType = file.getBlob().getContentType();
      
      if (isSupportedFileType(mimeType)) {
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
    
    if (sheet.getLastRow() === 0) {
      const headers = ['File Name', 'Extracted Text', 'Text Length', 'Extraction Date'];
      if (options.includeStructuredData) {
        headers.push('Structured Data');
      }
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
    
    const startRow = sheet.getLastRow() + 1;
    const rows = [];
    
    extractedTexts.forEach(item => {
      const row = [
        item.fileName,
        item.text,
        item.text.length,
        new Date().toISOString()
      ];
      
      if (options.includeStructuredData && item.structuredData) {
        row.push(JSON.stringify(item.structuredData));
      } else if (options.includeStructuredData) {
        row.push('');
      }
      
      rows.push(row);
    });
    
    if (rows.length > 0) {
      const range = sheet.getRange(startRow, 1, rows.length, rows[0].length);
      range.setValues(rows);
      
      sheet.autoResizeColumns(1, rows[0].length);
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
          mimeType: file.getBlob().getContentType(),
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
 * Get user's Drive folders
 */
function getDriveFolders() {
  try {
    const folders = [];
    const folderIterator = DriveApp.getFolders();
    
    while (folderIterator.hasNext()) {
      const folder = folderIterator.next();
      folders.push({
        id: folder.getId(),
        name: folder.getName(),
        url: folder.getUrl()
      });
    }
    
    folders.sort((a, b) => a.name.localeCompare(b.name));
    
    return {
      success: true,
      folders: folders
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
      defaultDataType: 'general'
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
      defaultDataType: 'general'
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