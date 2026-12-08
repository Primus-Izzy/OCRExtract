# OCRExtract test report

Version 1.1.0, tested 2026-12-08. This version is built on the owner's remediated copy (August 2026, `/home/user/gsheet/OCRExtract`) with the findings and features of our review of the January 1.0.0 original merged in.

## How it was tested

| Suite | Command | Result |
|---|---|---|
| Static checks (syntax, sidebar/server wiring, menu handlers, Apps Script API typecheck, manifest scopes and advanced services, XSS heuristics) | `npm run check` | 0 errors, 0 warnings |
| Static + runtime smoke + unit tests | `npm test` | 34 tests, 34 pass, 0 fail |
| Browser tests (headless Chromium) | `npm run test:ui` | 5 tests, 5 pass, 0 fail |

- **Runtime smoke tests** (`test/smoke.test.mjs`) load the server code in the gas-mock Apps Script runtime, build the menu in `AuthMode.NONE` and `FULL`, run `onInstall`, and run every menu item on a sample spreadsheet.
- **Browser test** (`test-ui/ui.test.mjs`) opens the sidebar and the Help dialog in Chromium with `google.script.run` wired to the server code, fills the forms and clicks every button on every tab (it cannot choose files, so extraction buttons report "Choose an image or PDF file first").
- **Sidebar flow tests** (`test-ui/ocrextract-flows.test.mjs`). The first uploads files through the real file inputs: a HEIC photo is refused before upload; a PNG is extracted with a language hint, the cleaned text is shown (HTML in the text displayed as text), the temporary document is trashed, and Save to Sheet adds a row; two receipts and a text file are bulk-processed (the text file is skipped and listed, receipts saved to `OCR_Receipts` with their fields); an invoice's fields are shown and saved to `OCR_Invoices`; a table is saved to its own sheet with numbers as numbers; the history lists five operations; settings change the other tabs and invalid values are refused. The second works with files already in Google Drive (in the mock Drive): a file is found in the Drive list, filtered, picked and extracted and saved; two files are picked for a bulk run (a second click removes one) and written to `OCR_Receipts`; a folder with a markup-like name is found by name, picked and processed; an invoice is extracted from a pasted link; the history names the Drive operations. No page errors, console errors or unsendable return values are allowed.
- **Fake Drive OCR** (`test/fake-ocr.mjs`): the mock's Drive advanced service records calls without behaviour and its DocumentApp keeps no content, so the tests replace `Drive` with a recorder of `Files.create` (v3) or `Files.insert` (v2) that registers the temporary document in the mock's `DriveApp` (so trashing it with `DriveApp` is real), and `DocumentApp` with a typed stand-in that returns the "recognized" text configured for each uploaded file. Calling a method that does not exist in real Apps Script still fails.
- **Unit tests** (`test/ocrextract.test.mjs`, 19 tests) cover:
  - the menu in `AuthMode.NONE` (seven items including Process Drive Folder), menu items opening their tab, no external fonts, the Help dialog explaining what can be read and why Drive access is requested;
  - OCR: `Drive.Files.create` with the Google Docs type, the uploaded bytes and type, the `ocrLanguage` hint only when chosen; the text read with DocumentApp; the temporary document trashed, or kept and linked; `image/jpg` normalized; no other Drive files created; results deliverable through `google.script.run`;
  - upload checks before anything reaches Drive: no file, empty data, HEIC and Word files, files over 10 MB, unknown languages;
  - failures: no text found, a conversion error from Drive (rate limit), a document that cannot be read, with the temporary document trashed in every case;
  - clean-up keeps words (`like`, `iPhone`), numbers (`1O5`) and tabs while normalizing line breaks, non-breaking and zero-width spaces and blank lines;
  - field detection on typical invoices (US and European formats, total after a subtotal and tax), receipts, business cards (two layouts) and tables, including fields that are not found;
  - the results sheet: headers, text that looks like a formula kept as text, characters, dates, the Google Doc link, appended rows, text over 50,000 characters shortened with a note, the active sheet unchanged, a 1.0.0 results sheet getting the new column;
  - structured saving to `OCR_Invoices`, `OCR_Receipts` and `OCR_Business_Cards` in field order, tables to `OCR Table - <file>` sheets (numbers parsed, formula-like text kept as text, unique names), and friendly errors for missing tables or text;
  - the history: at most 30 entries and under the 9 KB property limit after 45 operations, newest first, times in the spreadsheet time zone, no email addresses, corrupted data ignored;
  - settings: defaults, values saved by 1.0.0, validation (batch size, sheet name, document type, language), the saved language, clean-up, results sheet and keep-document defaults used by extraction, reset;
  - Drive files: extraction by ID and by `/d/<id>` and `?id=` links, the type and size read from the metadata before any download, friendly errors (empty or malformed reference, unknown ID, a folder ID, a text file, over 10 MB, empty file), nothing converted on error, the original file untouched, the temporary document trashed;
  - the legacy Drive API v2 shape (`Files.insert` with `ocr` and `convert`) and a project without the Drive service (a message to enable it, also for uploads);
  - Drive bulk: IDs or links in an array or as lines, duplicates removed, a non-ID refused with its text, failures listed with their ID, results written to the results sheet or to `OCR_Invoices`, one history entry per run, the file limit, and a run that stops cleanly before the six-minute limit (the clock is advanced in the test) reporting the files left;
  - Drive folders: only supported files directly inside the folder (subfolders, other types and trashed files left out), processed in name order up to the limit, a folder link accepted, a scan limit for huge folders, friendly errors (wrong ID, a file instead of a folder, empty folder, folder without supported files), history entry;
  - Drive lists: images and PDFs that are not trashed, newest first, plain data (no `Date`), limit; folders by name with the name escaped in the query, truncation.

## The owner's remediated version (August 2026)

The owner's copy is the base of this version. What it had already fixed or added:

- **Real OCR** (`Code.gs:136-208`): `Drive.Files.create` (v3) or `Drive.Files.insert` (v2) converts the file to a Google Doc with OCR, `DocumentApp` reads the text, the temporary document is trashed in `finally`, and a missing Drive service gives an explicit message instead of empty text. Kept.
- Features around Drive files: extraction by file ID, a Drive file picker (`getDriveOCRFiles`), bulk processing by file IDs with a six-minute time budget, **folder processing** (`processDriveFolder`) and a bounded folder search (`getDriveFolders`). Kept and merged with our upload design.
- Structured data is returned beside the text, `escapeHtml` and data attributes in the sidebar, `createAddonMenu()`, a manifest with the `drive` scope (documented in their README: "the broad `drive` scope is required because the add-on reads files the user selects anywhere in their Drive"), no fixed pauses.
- Unproven live: `WAVES.md` lists OCRExtract (Drive OCR) among the integrations that had never run.

Line numbers below refer to the owner's files (`Code.gs`, `Sidebar.html`, `appsscript.json`).

## Our 17 findings against the owner's version

Result: **6 already fixed** by the owner (kept), **1 partly fixed**, and **10 still present**, which are fixed here.

| # | Our finding | Owner's version | What this version does |
|---|---|---|---|
| 1 | OCR never ran (`DriveApp.createFile` does not convert) | Fixed: `Code.gs:153-199` | Kept, including the v2/v3 handling and the missing-service message; the temporary document is trashed through `DriveApp` (as theirs) |
| 2 | Fixed pauses of 3 s, 5 s and 2 s | Fixed | Kept |
| 3 | Files by ID, browsing and listing all folders, a `getBlob()` per file just to read the type | Partly fixed: type from `getMimeType()` (`Code.gs:304`), bounded `getDriveFolders` (`598-632`). The full `drive` scope stays, by the owner's decision | Kept as the owner's feature; the scope is documented as restricted and needed for Drive files (README, `marketplace.json`, Help). Uploads were added so that files outside Drive need no Drive access either |
| 4 | "Clean text" destroyed text | Still present: `Code.gs:519-531` (verified: "I like my iPhone" became "I Iike my i Phone", "1O5" became "15", all line breaks removed) | Safe clean-up of spaces and blank lines only |
| 5 | Structured data replaced the text with an object | Fixed (`Code.gs:105-110`) | Kept; fields are shown as a table and saved per document type |
| 6 | Invoice number matched words; totals took the first match and needed `digits.dd` | Still present: `Code.gs:418-442` (verified: "INVOICE DATE: 03/04/2026" gave the invoice number "DATE", "Total 1,075.00" gave "1,00") | Rewritten detection (last non-subtotal total, separators, currencies, due date) |
| 7 | Save Structured Data to Sheet was simulated | Fixed: `Sidebar.html:866-885` saves the fields as one JSON cell | One column per field in `OCR_Invoices`, `OCR_Receipts`, `OCR_Business_Cards`; tables to their own sheet |
| 8 | Progress bars were timers that ran to 90% | Still present: `Sidebar.html:662-667`, `787-792` | Real per-file progress for uploads; an indeterminate bar with a plain message while Google reads Drive files |
| 9 | History in one property (100 entries, 9 KB limit) with the user's email | Still present: `Code.gs:666-689` (verified: 60 operations made 9,161 characters; the email is stored) | Compact entries, last 30, under 8 KB, no email |
| 10 | `clearSheet` could wipe a sheet | Still present: `Code.gs:347-349` (verified: callable from the browser with any sheet name) | Results are only appended; `writeExtractedTextToSheet` is gone |
| 11 | ISO text dates, `autoResizeColumns` on long text, `setValues` failing over 50,000 characters, text starting with `=` stored as a formula | Still present: `Code.gs:343-390` (verified: `=HYPERLINK(...)` and `=IMPORTXML(...)` from a scan or a file name became live formulas) | Real dates, fixed widths, long text shortened with a note, all text stored as text |
| 12 | Unescaped `innerHTML`, data in inline handlers | Fixed (`escapeHtml`, data attributes: `Sidebar.html:524-545`) | Kept |
| 13 | `switchTab` and `filterByType` read the global `event` | Still present: `Sidebar.html:497`, `564` | Tabs and chips use data attributes |
| 14 | `createMenu`; every menu item opened the first tab | `createAddonMenu` fixed; still present: `Code.gs:39-53` (all items call `showSidebar()`) | Each item opens its tab (Single, Bulk, Drive Folder, Structured, Settings) |
| 15 | Help was a short alert advertising the folder feature | Not a bug now (the folder feature works) | A Help dialog with full instructions for both kinds of files |
| 16 | Settings saved unvalidated | Still present: `Code.gs:727-735` (verified: `maxFilesPerBatch: "abc"` and an empty sheet name saved) | Validated settings, all used |
| 17 | Google Fonts and Material Icons loaded from Google's servers | Still present: `Sidebar.html:8-9` | System fonts, no external requests |

## New bugs found in the owner's version

| # | Where | Symptom | Fix |
|---|---|---|---|
| N1 | `appsscript.json:2-18` | `"timeZone": "Africa/Lagos"` hard-coded; the `userinfo.email` scope only fed the history's email field | `"timeZone": "Etc/UTC"`; scope removed with the email |
| N2 | `Code.gs:555-576` | `getDriveOCRFiles` queried `mimeType='...'` without `trashed = false`, so files in the trash were offered, and it took an arbitrary 25 per type before sorting by date, so "newest first" was only within that subset | `trashed = false` and a type/trash check on every file; the sort covers all listed files |
| N3 | `Code.gs:294-338` | Folder processing read the type of every file in the folder with no limit (a folder with thousands of files could run out of time) and processed files in Drive's arbitrary order | Scans at most 500 supported files, processes them in name order, and reports files not processed |
| N4 | `Code.gs:78-134` | A wrong or foreign file ID, or a folder ID, showed the raw `Exception: No item with the given ID...`; file IDs pasted as links did not work (the UI told users to copy the ID from a "shareable link") | Links and IDs are both accepted; friendly messages |
| N5 | `Code.gs:343-390` (`writeExtractedTextToSheet(…, {sheetName})`) | The sheet name came from the browser, so any sheet of the spreadsheet could be appended to (or cleared, finding 10) by name | The sheet is chosen by the add-on (settings or the document type) |
| N6 | `Sidebar.html:566-580` | The bulk list showed "File 1", "File 2" instead of file names | Drive file names appear in the pickers and in the results |
| N7 | `Code.gs` (ours) | Static text at 10 px (`.file-icon`) found by the owner's `ux` checker | 11 px |

## Features

- **Kept from the owner:** Drive OCR for Drive files by ID, the Drive file picker, bulk processing with the six-minute time budget and the "stopped early" report, folder processing with the bounded folder search, the legacy Drive v2 handling, the "advanced service not enabled" message, the `drive` + `documents` scopes and the honest README notes about quality and shared sheets.
- **Ported from our review:** uploads from the computer (single, multiple), the language hint (automatic by default; the owner's default forced English), keeping the converted Google Doc, document types with per-type sheets, field detection that handles common formats, table detection with numbers as numbers, safe clean-up, safe text storage and real dates, a compact history, validated settings, the Help dialog, a menu whose items open their tabs, and no external requests from the sidebar.
- **Changed:** Drive files and uploads share one extraction path, so every option (language, clean-up, document type, keep the Doc, write to sheet) works for both. Drive batches report their result when the run ends (one indeterminate progress bar), because the server runs them in one call; uploads report per file.
- **Removed:** nothing the owner built was removed as broken. `writeExtractedTextToSheet` (with its destructive `clearSheet` option and browser-chosen sheet name), the unused `includeStructuredData` setting and `getCurrentSheetInfo` are replaced or gone (findings 10, 16, N5).

## Results of the checkers

- `npm run check` (ours): 0 errors, 0 warnings. The checker does not flag the full `drive` scope as restricted when the code uses `DriveApp` (it accepts `drive.file` or `drive`); the restricted scope is documented in the README, Help, `marketplace.json` and the scope table above.
- The owner's checkers (`/home/user/gsheet/tools`, run on the final `src/` in a scratch layout): `wiring`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`, `run`, `formula`, `injection`, `tz`, `stub`, `dead` and `blast` report no findings; `ux` reported a 10 px `.file-icon` (fixed, N7); `smoke` loads every HTML file without errors. `idtest`, `crud`, `undo`, `finance`, `logic`, `locale`, `preview` and `silent` found nothing to exercise in OCRExtract. There were no disagreements between their checkers and ours.

## Known limitations

- Reading files that are already in Google Drive needs the full `drive` scope, which Google classes as restricted (a public Marketplace listing needs Google's verification and an annual third-party security assessment). It is kept because it is the owner's core feature; the upload path does not need it. If Drive files were ever dropped, the scope could be reduced to `drive.file` and the warning would disappear.
- Folder processing reads the files directly inside a folder, at most 500 supported files are scanned and 50 processed per run; subfolders are not searched. A Drive batch runs in one server call (up to the six-minute limit, then it stops and reports what is left) and reports when it ends.
- The lists in the pickers show at most 100 Drive files and 100 folders; type a name to narrow them.
- Google's OCR handles JPEG, PNG, GIF and PDF. Google recommends files of 2 MB or less, and may only convert the first pages of long PDFs. OCRExtract accepts files up to 10 MB.
- Field and table detection are heuristics based on common labels and layouts; values are saved as recognized (text), so check them.
- Uploaded files are read one at a time from the sidebar (keep the sidebar open until it finishes).
- **The OCR conversion has never run against real Google Drive.** The tests use a fake for Drive's conversion, and the mock's Drive search ignores its query (the add-on also checks the type and the trash flag of every file it gets back, which the tests exercise). The real conversion, OCR quality, trashing, the Drive pickers and the folder scan need the manual checks below.
- Mock limitations worked around in the tests: the Drive advanced service is a permissive recorder (replaced by `test/fake-ocr.mjs`), DocumentApp documents keep no text, `DriveApp.searchFiles`/`searchFolders` ignore the query, and the run's clock is advanced by replacing `Date.now` in the time-limit test.

## Manual checklist for real Google Sheets

1. Install the test deployment; check that **Extensions > OCRExtract** shows seven items (including **Process Drive Folder**) before authorizing. The consent screen lists the four scopes in the README, including full Drive access (restricted), and Google shows its "not verified" warning for a test deployment.
2. **Extract from Single File**, source **On my computer**, with a phone photo of a printed page (JPEG): the text appears within seconds; Save to Sheet adds a row to `OCR_Results`. In Drive, the temporary "OCR - ..." document is in the trash.
3. Repeat with **Keep the converted Google Doc**: the link opens the document in your Drive.
4. Try a two-page PDF and a HEIC photo: the PDF's text appears; the HEIC file is refused with a message.
5. Source **In my Google Drive**: click **Browse my Drive images and PDFs** (the list loads within a few seconds, does not include files in the trash, shows newest first), pick a file, extract; then paste the same file's share link instead; then paste a folder's link: a message says no file was found.
6. **Bulk OCR Processing** with three receipts and document type Receipts, once uploaded and once from Drive: three rows in `OCR_Receipts` with merchant, date, time, total and tax; check them against the receipts.
7. **Process Drive Folder** on a folder with a few scans, a text file and a subfolder: only the scans directly inside are processed, in name order; set the limit to 2 and check the summary says one file was not processed. Search for a folder by name.
8. **Structured Data** with an invoice and a business card; then a scanned price list as Table Data: a new sheet with the table.
9. Set the language to French in Settings and extract a French document; check accents.
10. Open the History tab: the latest operations (including the Drive and folder runs) are listed with times in the spreadsheet's time zone and no email addresses.
11. Formula injection (`LIVE_TEST_FINDINGS.md`): scan an image whose text is `=1+1` and name a file `=HYPERLINK("https://example.com","x").png`; save both: the cells show the text, not `2` or a link.
12. Set the spreadsheet's time zone to a zone other than UTC and check the dates in the results sheet and the history use it.
