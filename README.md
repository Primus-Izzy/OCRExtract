# OCRExtract

**Extract text from images and PDFs into Google Sheets with Google Drive's OCR, including invoice, receipt and business card fields and tables.**

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)
Repository: <https://github.com/Primus-Izzy/OCRExtract> · Website: <https://primus-izzy.github.io/OCRExtract/>

## Features

- **Single file**: choose a JPEG, PNG, GIF or PDF from your computer, or a file that is already in your Google Drive (paste its link or ID, or pick it from a list of your Drive images and PDFs), and get its text in the sidebar, then save it to the results sheet (`OCR_Results`): file name, text, number of characters, date, and a link to the Google Doc if you keep it.
- **Bulk processing**: choose several files at once, or list Drive files (links or IDs, or pick them); uploaded files are read one after another with real progress, Drive files in one run that stops cleanly before the six-minute limit and says how many files were left. The results are written to the sheet. Files of the wrong type or over 10 MB are skipped and listed.
- **Drive folder**: paste a folder link or ID, or find a folder by name, and process the images and PDFs directly inside it (up to 50 files per run, in name order; subfolders are not searched), with the same options as bulk processing.
- **Structured data**: for invoices (number, invoice date, due date, total, email), receipts (merchant, date, time, total, tax) and business cards (name, email, phone, website) OCRExtract looks for the usual labels and saves one row per document in `OCR_Invoices`, `OCR_Receipts` or `OCR_Business_Cards`. **Tables** (columns separated by tabs or several spaces) are saved to a new sheet, with numbers as numbers.
- **Language hint** for Google's OCR (automatic detection by default).
- **Clean-up** that trims spaces, normalizes line breaks and removes runs of blank lines, without changing words or numbers.
- **Keep the Google Doc** option: the converted document stays in your Drive with the full text (cells hold at most 50,000 characters; longer text is shortened in the sheet).
- Text that starts with `=`, `+`, `-` or `@` is always stored as text, never as a formula.
- **History** of the last 30 operations, and **Settings** for the defaults.

## What OCRExtract can read, and why it asks for access to your Drive

OCRExtract reads images and PDFs from two places: files you **upload from your computer** through the sidebar, and files **already in your Google Drive** (by link or ID, picked from a list, or from a Drive folder). Reading files anywhere in your Drive needs the full-Drive permission `https://www.googleapis.com/auth/drive`, which Google classes as **restricted**: a public Marketplace listing with it needs Google's verification and an annual third-party security assessment. It is requested because "extract text from the files in my Drive" is a core feature; OCRExtract uses it only for the files and folders you name or pick, and to create and trash its temporary conversion document. Files you upload do not need it.

| What | Permission used |
|---|---|
| Open the Drive file or folder you name or pick, list your Drive images, PDFs and folders for the pickers | `drive` (restricted) |
| Convert the file to a temporary Google Doc with Drive's OCR (Drive API v3 advanced service), then move it to the trash (or keep it if you ask) | `drive` |
| Read the text of that Google Doc | `documents` |
| Write the results to the spreadsheet | `spreadsheets.currentonly` |
| Show the menu, sidebar and Help | `script.container.ui` |

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. In **Project Settings** (gear icon), tick **Show "appsscript.json" manifest file in editor**.
4. For every file in [`src/`](src/), create a file with the same name in the editor and paste its contents:
   `Code.gs` (script file), `appsscript.json` (replace the existing one), and the HTML files `Sidebar`, `Styles` and `Help`
   (**+ > HTML**, enter the name without `.html`).
5. The manifest enables the **Drive API** advanced service (v3). If the editor does not pick it up, add it under **Services > Drive API**.
6. Save, then reload the spreadsheet. The menu appears under **Extensions** (as **OCRExtract** once installed as an add-on; a script added this way may show it under the project's name).
7. The first time you use a menu item, Google asks you to authorize the script.

**(b) With [clasp](https://github.com/google/clasp)** (Node.js 20 or later)

1. Turn on the Apps Script API at <https://script.google.com/home/usersettings>.
2. In this folder run:
   ```bash
   npm install
   npm run deploy -- login
   npm run deploy -- setup
   npm run deploy -- push
   ```
3. Open the project (`npm run deploy -- open`, or <https://script.google.com>) and choose **Deploy > Test deployments > Install**, then open a spreadsheet and use **Extensions > OCRExtract**.

## Usage

1. **One file:** **Extensions > OCRExtract > Extract from Single File**. Choose **On my computer** and an image or PDF, or **In my Google Drive** and paste a link or ID (or click **Browse my Drive images and PDFs** and pick the file). Optionally choose a language, and click **Extract Text**. Then click **Save to Sheet**.
2. **Many files:** **Extensions > OCRExtract > Bulk OCR Processing**. Choose several files (or Drive links and IDs, one per line), the document type (general text, invoices, receipts, business cards or tables) and click **Process All Files**.
3. **A Drive folder:** **Extensions > OCRExtract > Process Drive Folder**. Paste the folder's link or ID, or search your folders by name and pick one, set the maximum number of files and click **Process Folder**.
4. **Fields and tables:** **Extensions > OCRExtract > Structured Data**. Pick Invoice, Receipt, Business Card or Table Data, choose a file (from your computer or Drive) and click **Extract Structured Data**; check the fields and click **Save Structured Data to Sheet**.
5. **History and settings:** the History tab lists recent operations; **Extensions > OCRExtract > Settings** sets the batch size, language, clean-up, results sheet name, default document type and whether converted documents are kept.
6. **Help** explains all of this inside Google Sheets.

Tips: sharp, well-lit scans with horizontal text work best. Google recommends files of 2 MB or less, and may only read the first pages of long PDFs.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/drive` | **Restricted scope.** Open the Drive files and folders you name or pick, list your Drive images, PDFs and folders for the pickers, create the temporary Google Doc that Drive's OCR makes from a file, and move it to the trash afterwards (or keep it when you ask). Needed because OCRExtract reads files that are already in your Drive. A public Marketplace listing with this scope needs Google's verification and an annual third-party security assessment. |
| `https://www.googleapis.com/auth/documents` | Read the recognized text from that Google Doc. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Write the results to sheets in this spreadsheet. Only the spreadsheet where you use the add-on. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the OCRExtract menu, sidebar and Help dialog inside Google Sheets. |

## Privacy

- The files you upload, and the Drive files you choose, are converted to text by Google Drive's OCR in **your own Google Drive** (a temporary Google Doc), read, and moved to the trash unless you keep them. **No data is sent to any service outside Google.**
- OCRExtract opens only the Drive files and folders you name or pick; the lists in the pickers (names, sizes and dates of your images, PDFs and folders) are shown to you in the sidebar and are not stored.
- The extracted text is written in full to a sheet of the spreadsheet: anyone who can open the spreadsheet can read it. Do not save text from sensitive documents into a shared spreadsheet.
- Extracted text is written only to the spreadsheet where you use it. The history (file and folder names and counts of the last 30 operations, no email addresses) and the settings are stored in the spreadsheet's document properties.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # renders the sidebar and Help dialog in headless Chromium and drives them
npm run check     # readable static-check report
```

`npm run test:ui` needs Chromium for Playwright: `npx playwright install chromium`.

Layout:

- `src/` - the add-on: `Code.gs` (menu, OCR through the Drive API for uploads and Drive files and folders, field detection, sheets, history, settings), `Sidebar.html`, `Help.html`, `Styles.html` (shared CSS) and `appsscript.json` (with the Drive v3 advanced service).
- `test/` - static, smoke and unit tests (`ocrextract.test.mjs`) and `fake-ocr.mjs`, a stand-in for Drive's OCR used by the tests.
- `test-ui/` - browser tests, including `ocrextract-flows.test.mjs`, which uploads files through the sidebar.
- `tools/` - the Apps Script mock (`gas-mock`), the static checker, the browser harness and the clasp deploy helper.

There is no `specs/` folder for this add-on; this README describes what it does.

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: <https://github.com/Primus-Izzy/OCRExtract/issues>. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT - see [LICENSE](LICENSE).
