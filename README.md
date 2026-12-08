# OCRExtract

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

OCRExtract extracts text from images and PDFs stored in your Google Drive and writes it
into a Google Sheet. It uses Drive's own OCR, so there is no third-party OCR service and
no API key.

## 2. How the OCR actually works

Drive runs OCR as part of an **import conversion**: when an image or a scanned PDF is
uploaded with the target mime type set to Google Docs, Drive recognises the text and puts
it in the resulting document. OCRExtract does exactly that:

1. `Drive.Files.create({name, mimeType: 'application/vnd.google-apps.document'}, blob,
   {ocrLanguage})` — the Drive Advanced Service v3 call. If the project has the legacy v2
   service enabled instead, `Drive.Files.insert(..., {ocr: true, ocrLanguage, convert: true})`
   is used; both shapes are handled.
2. `DocumentApp.openById(id).getBody().getText()` reads the recognised text.
3. The temporary document is trashed in a `finally` block, so it is removed even when the
   read fails.

> `DriveApp.createFile(name, blob, mimeType)` does **not** perform OCR — that signature
> takes string content and does no conversion. Earlier versions of this add-on used it and
> therefore never extracted any text. There is also no "wait for OCR" sleep: the
> conversion call returns after the conversion has happened.

### Requirement

The **Drive API advanced service must be enabled** for the script project
(Extensions → Apps Script → Services → add "Drive API"). `appsscript.json` declares it, so
a fresh deployment picks it up. If it is missing, extraction stops with an explicit error
rather than silently returning empty text.

## 3. Features

* **Single file** — pick a file from Drive (or paste a file ID) and extract its text.
* **Bulk** — select several files. Processing stops cleanly when it approaches the
  Apps Script six-minute execution limit and reports how many files were left unprocessed
  instead of dying mid-run.
* **Folder** — process the supported files inside a Drive folder.
* **Structured data** — regex parsers for invoices, receipts, business cards and
  whitespace-delimited tables. These are heuristics over the OCR text, not a trained
  document parser; they return only the fields they actually match.
* **Text cleanup** — optional whitespace normalisation and a few common OCR confusions
  (`0`/`O`, `1`/`l`). It is a heuristic and can change correct text.
* **Write to sheet** — appends `File Name / Extracted Text / Text Length / Extraction Date`
  rows to a results sheet (`OCR_Results` by default).
* **History** — the last 100 operations are logged in Document Properties.
* **Language hint** — an ISO 639-1 code passed to Drive to guide recognition. It does not
  translate.

Supported input types: `image/jpeg`, `image/png`, `image/gif`, `application/pdf`.

## 4. Performance notes

* File type is read with `getMimeType()` (a metadata read). An earlier version called
  `getBlob().getContentType()`, which downloads the entire file just to learn its type.
* The folder browser is bounded: `getDriveFolders(nameQuery, limit)` searches by name and
  caps results (default 100, max 200), and tells you when the list was truncated. Walking
  every folder in a Drive account cannot finish inside the execution limit.
* Every extraction is one Drive upload plus one Docs read, so throughput is governed by
  Drive conversion time and daily Drive quota.

## 5. Technical stack

* **Backend:** Google Apps Script (V8), Drive Advanced Service, `DriveApp`, `DocumentApp`.
* **Frontend:** HTML Service sidebar. Server data is escaped with the file-local
  `escapeHtml` helper before insertion into the DOM.
* **Scopes:** `spreadsheets.currentonly`, `script.container.ui`, `drive`, `documents`,
  `userinfo.email`. The broad `drive` scope is required because the add-on reads files the
  user selects anywhere in their Drive and creates the temporary conversion document;
  `drive.file` would only reach files this add-on itself created.

## 6. Known limitations

* OCR quality depends entirely on the source image. Low-resolution scans, skew and
  handwriting all degrade results.
* A file that Drive converts but that contains no recognisable text is reported as
  "no text could be extracted", not as a success.
* Temporary conversion documents are created in the Drive root before being trashed, so
  brief Drive storage is used during processing.
* Extracted text is written into a sheet in full; anyone with access to the spreadsheet can
  read it. Do not OCR sensitive documents into a shared sheet without checking who has
  access.
