# OCRExtract

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

OCRExtract is a Google Sheets add-on that allows you to extract text from images and PDFs in your Google Drive and import it into a Google Sheet. It uses Google Drive's built-in OCR (Optical Character Recognition) capabilities, so there is no need for an external OCR service or API key. This makes it a simple and free solution for basic OCR tasks.

## 2. Core Features

*   **Drive File Picker:**
    *   Use the Google Drive file picker to select one or more images or PDFs to process.
*   **OCR Extraction:**
    *   For each selected file, the add-on will use Drive's built-in OCR to extract the text.
*   **Import to Sheets:**
    *   The extracted text will be imported into a new sheet in your active spreadsheet.
    *   Each file's text will be placed in a separate row.

## 3. Technical Stack

*   **Backend:** Google Apps Script, using the `Drive` Advanced Service.
*   **Frontend:** A sidebar built with HTML Service for selecting files and initiating the OCR process.
*   **Data Storage:** The add-on does not store any user data. It reads files from Drive and writes the extracted text to the active sheet.

## 4. Implementation Roadmap

### Phase 1: Single File OCR (MVP)
*   Implement the core functionality of extracting text from a single image or PDF.
*   Create a simple sidebar UI that allows the user to select a file from Drive.
*   The extracted text will be placed in the active cell.

### Phase 2: Bulk OCR
*   Add the ability to process multiple files at once.
*   The extracted text from each file will be placed in a new row in the sheet.

### Phase 3: Structured Data Extraction
*   Add features for extracting structured data from documents, such as invoices or receipts.
*   This could involve using regular expressions or other parsing techniques to identify and extract specific fields.

### Phase 4: Scheduled OCR
*   Allow users to schedule OCR jobs to run on a recurring basis.
*   For example, you could set up a job to automatically OCR all new files that are added to a specific Drive folder.

## 5. Market and Competition

*   **Target Audience:** Anyone who needs to extract text from images or PDFs.
*   **Key Competitors:** There are many OCR tools available, both as standalone applications and as part of larger platforms. However, OCRExtract provides a simple and free solution that is deeply integrated with Google Workspace.
*   **Competitive Advantage:**
    *   **No External Service Required:** Uses Drive's built-in OCR, so there is no need for a separate API key or subscription.
    *   **Simplicity:** Easy to use, with a simple and intuitive interface.
    *   **Cost-Effective:** A free alternative to paid OCR services.

## 6. Go-To-Market Strategy

*   **Positioning:** "The easiest way to get text out of your images and PDFs."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials on how to use OCRExtract for common use cases, such as converting scanned documents to text or extracting data from invoices.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **Drive API usage:** The number of files that can be processed per day is limited.
    *   **Script runtime:** OCR can be a slow process, so the script may time out on large files or a large number of files.
*   **Important Considerations:**
    *   The accuracy of the OCR is dependent on the quality of the source image or PDF.
    *   The add-on should provide clear feedback to the user about the progress of the OCR process.
