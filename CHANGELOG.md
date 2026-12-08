# Changelog

## 1.1.0 - 2026-12-08

### Fixed

- **OCR never worked.** Files were copied with `DriveApp.createFile(name, blob, 'application/vnd.google-apps.document')`, which does not convert anything, followed by a fixed 3-5 second pause; reading the "document" failed and every file reported "No text could be extracted". Files are now converted with the Drive API (v3) `Files.create` with the Google Docs type and an optional OCR language, the text is read with DocumentApp, and the temporary document is moved to the trash (also when reading fails).
- **"Clean and improve extracted text" damaged the text**: it joined all lines into one, split words like "iPhone" ("i Phone"), turned words starting with "l" into "I" ("like" became "Iike") and deleted letters inside numbers ("1O5" became "15"). Clean-up now only trims spaces and blank lines.
- Structured extraction replaced the text with an object, so the sidebar never showed any fields ("No structured data found" every time); the invoice number was often a word ("INVOICE DATE" gave "Invoice") and the total was the first number after "total" (often the subtotal). Fields are now returned and shown, invoice numbers must contain a digit, and the total is the last total that is not a subtotal.
- **Save Structured Data to Sheet was simulated** ("functionality would be implemented here"). Invoices, receipts and business cards are saved to their own sheets with one column per field, and tables to a new sheet.
- The progress bars were timers that filled up regardless of the work; bulk processing now shows the real file being processed.
- The history was stored in one document property and silently stopped growing after about 38 entries (the 9 KB limit). It is now kept small (the last 30 operations) and no longer records the user's email address.
- Results could clear the results sheet (`clearSheet`), stored dates as text, used `autoResizeColumns` on long text, failed on text over 50,000 characters, and stored text starting with `=` as a formula.
- File names and history entries were inserted into the sidebar without escaping, including inside inline `onclick` handlers; tab and filter switching relied on the browser's global `event`.
- Menu items all opened the sidebar on the first tab, the menu used `createMenu`, and Help was a short alert.

### Added

- Upload from your computer (single file and several at once), with type and size checks in the browser and on the server.
- Files that are already in Google Drive: by link or ID or picked from a list of your Drive images and PDFs (single file, bulk and structured data), and **Process Drive Folder** for the images and PDFs directly inside a folder (found by name or by link). The type and size are read from the metadata before any download, a Drive batch stops cleanly before the six-minute limit and says how many files were left, the pickers skip files in the trash, and a project without the Drive advanced service gets a message to enable it (the legacy Drive API v2 shape is handled too).
- OCR language hint, "Keep the converted Google Doc" option with a link to the document, and a document type for bulk processing (general text, invoices, receipts, business cards, tables).
- Field detection for invoices, receipts and business cards that handles common formats (US and European amounts, several date formats, labelled phone numbers, websites), and table detection that keeps numbers as numbers.
- Help dialog explaining what can be read and why, `appsscript.json` with the Drive v3 advanced service and the scopes the code uses, unit tests and browser tests.

### Changed

- Permissions: the full `drive` scope (restricted; needed to read files that are already in Drive) and `documents` to read the converted text. A public Marketplace listing therefore needs Google's verification and security assessment. The user's email address is no longer read (the `userinfo.email` scope is gone) and the manifest time zone is `Etc/UTC`.
- The results sheet gets a "Google Doc" column; sheets created by 1.0.0 keep their rows and get the new header.
- The sidebar no longer loads fonts and icons from Google Fonts.

### Removed

- The unused `getCurrentSheetInfo` function, the 2-second pause every three files, the destructive `clearSheet` option and the unused "include structured data" setting.

## 1.0.0

- Original release: sidebar with Single File, Bulk Process, Folder, Structured, History and Settings tabs, working on Drive file and folder IDs.
