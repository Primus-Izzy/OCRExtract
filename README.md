# OCRExtract

**Extract text from images and PDFs into Google Sheets with Google Drive's OCR, including invoice, receipt and business card fields and tables.**

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)
Repository: <https://github.com/Primus-Izzy/OCRExtract> · Website: <https://primus-izzy.github.io/OCRExtract/>

## Features

- **Single file**: choose a JPEG, PNG, GIF or PDF from your computer, or pick one in your Google Drive with Google's file picker, and get its text in the sidebar, then save it to the results sheet (`OCR_Results`): file name, text, number of characters, date, and a link to the Google Doc if you keep it.
- **Bulk processing**: choose several files from your computer at once, or select several Drive files at once in the picker (up to the Max Files per Batch setting: 10 unless you change it, 20 at most). Uploaded files are read one after another with real progress; Drive files in one run that stops cleanly before the six-minute limit and says how many files were left. The results are written to the sheet. Files of the wrong type, over 10 MB or empty are skipped and listed.
- **Files in a Drive folder**: open the folder in the picker and select its files (a folder itself cannot be picked, see below).
- **Structured data**: for invoices (number, invoice date, due date, total, email), receipts (merchant, date, time, total, tax) and business cards (name, email, phone, website) OCRExtract looks for the usual labels and saves one row per document in `OCR_Invoices`, `OCR_Receipts` or `OCR_Business_Cards`. **Tables** (columns separated by tabs or several spaces) are saved to a new sheet, with numbers as numbers.
- **Language hint** for Google's OCR (automatic detection by default).
- **Clean-up** that trims spaces, normalizes line breaks and removes runs of blank lines, without changing words or numbers.
- **Keep the Google Doc** option: the converted document stays in your Drive with the full text (cells hold at most 50,000 characters; longer text is shortened in the sheet).
- Text that starts with `=`, `+`, `-` or `@` is always stored as text, never as a formula.
- **History** of the last 30 operations, and **Settings** for the defaults.

## What OCRExtract can open in your Drive

OCRExtract reads images and PDFs from two places: files you **upload from your computer** through the sidebar, and files in your **Google Drive that you pick** in Google's file picker.

It asks for the `drive.file` permission, not for access to your whole Drive. In plain words, `drive.file` means OCRExtract can open:

- the files you pick in the picker (Google's own window; you see your Drive there, OCRExtract does not), and
- the files it creates itself: the temporary Google Docs that Drive's OCR makes from your files.

It cannot see, list or search anything else in your Drive. So:

- **There is no box for a Drive link or file ID any more.** Google refuses every file OCRExtract was not given through the picker; when that happens OCRExtract tells you "OCRExtract can only read files you pick or upload. Use Pick files to give it access." Pick the file instead.
- **A folder cannot be processed as a whole.** Picking a folder does not give access to the files inside it. Open the folder in the picker and select its files (Shift-click selects a range).
- Picking gives OCRExtract access to that file only, and the picker shows images and PDFs only.

| What | Permission used |
|---|---|
| Open the Drive files you pick | `drive.file` |
| Convert the file to a temporary Google Doc with Drive's OCR (Drive API v3 advanced service), then move it to the trash (or keep it if you ask) | `drive.file` (the add-on created that document) |
| Read the text of that Google Doc | `documents` |
| Write the results to the spreadsheet | `spreadsheets.currentonly` |
| Show the menu, sidebar, picker and Help | `script.container.ui` |

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. In **Project Settings** (gear icon), tick **Show "appsscript.json" manifest file in editor**.
4. For every file in [`src/`](src/), create a file with the same name in the editor and paste its contents:
   `Code.gs` (script file), `appsscript.json` (replace the existing one), and the HTML files `Sidebar`, `Picker`, `Styles` and `Help`
   (**+ > HTML**, enter the name without `.html`).
5. The manifest enables the **Drive API** advanced service (v3). If the editor does not pick it up, add it under **Services > Drive API**.
6. Save, then reload the spreadsheet. The menu appears under **Extensions** (as **OCRExtract** once installed as an add-on; a script added this way may show it under the project's name).
7. The first time you use a menu item, Google asks you to authorize the script.
8. Uploads from your computer work now. To pick files from Google Drive, set up the file picker (below); until then the picker says it is not set up yet.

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

### Setting up the file picker (once, by the publisher)

The picker is Google's: it needs an API key and the number of the Google Cloud project behind the script. They are kept in **script properties**, never in the code, so they are not in this repository.

1. Give the Apps Script project a standard Google Cloud project: in the editor, **Project Settings > Google Cloud Platform (GCP) Project > Change project**, and enter the project number (the default project cannot enable APIs).
2. In that Cloud project, enable the **Google Picker API** (APIs & Services > Library).
3. Create an **API key** (APIs & Services > Credentials > Create credentials > API key) and restrict it to the Google Picker API.
4. In the Apps Script editor, **Project Settings > Script properties > Add script property**:
   - `PICKER_API_KEY`: the API key;
   - `PICKER_APP_ID`: the Cloud project number (shown on the project's dashboard; digits only).
5. Reload the spreadsheet and click **Pick file from Drive**: Google's picker opens and shows your images and PDFs.

If the app ID does not match the project whose OAuth client the script uses, the picker still opens but Google does not give OCRExtract access to the picked files; OCRExtract then says it could not open them and points to `PICKER_APP_ID`.

## Usage

1. **One file:** **Extensions > OCRExtract > Extract from Single File**. Choose **On my computer** and an image or PDF, or **In my Google Drive (pick it)**, click **Pick file from Drive** and choose the file in Google's picker; the sidebar shows the file's name and size. Optionally choose a language, and click **Extract Text**. Then click **Save to Sheet**.
2. **Many files:** **Extensions > OCRExtract > Bulk OCR Processing**. Choose several files from your computer, or choose **In my Google Drive (pick it)**, click **Pick files from Drive** and select the files in the picker (Shift-click for a range, Ctrl-click or Cmd-click to add files; up to Max Files per Batch). Choose the document type (general text, invoices, receipts, business cards or tables) and click **Process All Files**.
3. **The files in a Drive folder:** as in step 2: in the picker, open the folder and select its files.
4. **Fields and tables:** **Extensions > OCRExtract > Structured Data**. Pick Invoice, Receipt, Business Card or Table Data, choose a file (from your computer, or pick it in Drive) and click **Extract Structured Data**; check the fields and click **Save Structured Data to Sheet**.
5. **History and settings:** the History tab lists recent operations; **Extensions > OCRExtract > Settings** sets the batch size (also the most files you can pick at once), language, clean-up, results sheet name, default document type and whether converted documents are kept.
6. **Help** explains all of this inside Google Sheets.

If you close the picker with its X, the sidebar keeps waiting for a while: click **Stop waiting for the picker** and pick again.

Tips: sharp, well-lit scans with horizontal text work best. Google recommends files of 2 MB or less, and may only read the first pages of long PDFs.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/drive.file` | Open only the Drive files you pick in Google's file picker, create the temporary Google Doc that Drive's OCR makes from a file (or from an upload), and move it to the trash afterwards (or keep it when you ask). It gives no access to the rest of your Drive: OCRExtract cannot list, search or open other files. The picker also uses your sign-in (an access token passed to Google's picker in the dialog) to show you your Drive; OCRExtract does not store or log it. |
| `https://www.googleapis.com/auth/documents` | Read the recognized text from that Google Doc. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Write the results to sheets in this spreadsheet. Only the spreadsheet where you use the add-on. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the OCRExtract menu, sidebar, file picker dialog and Help dialog inside Google Sheets. |

## Privacy

- The files you upload, and the Drive files you pick, are converted to text by Google Drive's OCR in **your own Google Drive** (a temporary Google Doc), read, and moved to the trash unless you keep them. **No data is sent to any service outside Google.**
- OCRExtract can open only the Drive files you pick. The picker is Google's: it shows your Drive to you, and OCRExtract receives only the ID, name, type and link of the files you pick. The list of picked files is kept for up to 10 minutes in your own Apps Script cache, until the sidebar collects it.
- The extracted text is written in full to a sheet of the spreadsheet: anyone who can open the spreadsheet can read it. Do not save text from sensitive documents into a shared spreadsheet.
- Extracted text is written only to the spreadsheet where you use it. The history (file names and counts of the last 30 operations, no email addresses) and the settings are stored in the spreadsheet's document properties.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # renders the sidebar, the picker dialog and Help in headless Chromium and drives them
npm run check     # readable static-check report
```

`npm run test:ui` needs Chromium for Playwright: `npx playwright install chromium`.

Layout:

- `src/` - the add-on: `Code.gs` (menu, OCR through the Drive API for uploads and picked Drive files, the picker's server side, field detection, sheets, history, settings), `Sidebar.html`, `Picker.html` (the dialog with Google's file picker), `Help.html`, `Styles.html` (shared CSS) and `appsscript.json` (with the Drive v3 advanced service).
- `test/` - static, smoke and unit tests (`ocrextract.test.mjs`) and `fake-ocr.mjs`, a stand-in for Drive's OCR used by the tests.
- `test-ui/` - browser tests, including `ocrextract-flows.test.mjs`, which uploads files through the sidebar and picks Drive files through the picker dialog (with a stand-in for Google's picker).
- `tools/` - the Apps Script mock (`gas-mock`), the static checker, the browser harness and the clasp deploy helper.

There is no `specs/` folder for this add-on; this README describes what it does.

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: <https://github.com/Primus-Izzy/OCRExtract/issues>. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT - see [LICENSE](LICENSE).
