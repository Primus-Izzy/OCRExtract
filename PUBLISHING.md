# Publishing OCRExtract on the Google Workspace Marketplace

This guide takes OCRExtract from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for OCRExtract and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/OCRExtract/ |
| Privacy policy | https://primus-izzy.github.io/OCRExtract/privacy.html |
| Terms of service | https://primus-izzy.github.io/OCRExtract/terms.html |
| Support | https://github.com/Primus-Izzy/OCRExtract/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "OCRExtract" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > OCRExtract**.
The file picker works only after step 4, which sets it up.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `ocrextract`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.
3. The file picker. OCRExtract asks only for the files people pick with the Google Picker, so it needs
   the Picker API and two script properties:
   - **APIs & Services > Library**: enable **Google Picker API**.
   - **APIs & Services > Credentials > Create credentials > API key**. Edit the key and, under
     **API restrictions**, choose *Restrict key* and select only **Google Picker API**. This key is
     sent to people's browsers with the picker, so it must not be able to call anything else.
   - In the Apps Script editor: **Project Settings > Script properties > Add script property**, add
     `PICKER_API_KEY` (the API key) and `PICKER_APP_ID` (the project number from step 1). Script
     properties stay in your Apps Script project and are not part of this repository.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `OCRExtract` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Writes the extracted text, fields and tables to sheets in the spreadsheet where the add-on is used. Only that spreadsheet. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the OCRExtract menu, the sidebar and the Help dialog inside Google Sheets. |
| `https://www.googleapis.com/auth/drive.file` | See, edit, create, and delete only the specific Google Drive files the add-on uses | Opens only the Google Drive files the user picks in Google's file picker (the add-on cannot list, search or open any other file), creates the temporary Google Doc that Drive's OCR makes from a picked or uploaded file, and moves it to the trash afterwards (or keeps it when the user asks). The user's access token is passed to Google's picker in the add-on's dialog so that the picker can show the user's Drive; it is not stored or logged. |
| `https://www.googleapis.com/auth/documents` | See, edit, create, and delete your Google Docs documents | Reads the recognized text from the Google Doc that Google Drive's OCR creates from the file. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing OCRExtract, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "OCRExtract 1.2.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/OCRExtract/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | OCRExtract |
| Short description (200 characters max) | Extract text from images and PDFs with Google Drive's OCR into Google Sheets, with invoice, receipt and business card fields and tables. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Utilities |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/OCRExtract/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/OCRExtract/privacy.html |
| Support URL | https://github.com/Primus-Izzy/OCRExtract/issues |

Detailed description to paste:

```text
OCRExtract reads the text in your scans, photos and PDFs and puts it in Google Sheets. Choose a JPEG, PNG, GIF or PDF from your computer, or pick a file in your Google Drive with Google's file picker, and Google Drive's built-in OCR recognizes the text. Save it to a results sheet with the file name, the number of characters and the date.

Process several files at once: select them on your computer, or select up to 20 Drive files at once in the picker (for example all the scans in a folder). The results are written to the sheet, a run stops cleanly before Google's time limit and says how many files were left, and files of the wrong type or over 10 MB are skipped and listed.

For invoices, receipts and business cards, OCRExtract looks for the usual labels and saves one row per document with columns such as invoice number, dates, total, tax, merchant, name, email, phone and website. Tables in a scan become a new sheet with numbers as numbers. The detection is a best effort, so the values and the full text are always shown for checking.

Pick a language hint for better recognition, clean up spacing without changing words or numbers, and keep the converted Google Doc when you want the full text of a long document.

OCRExtract does not ask for access to your whole Drive: it can open only the files you pick in Google's file picker and the temporary documents it creates itself. Nothing is sent to any service outside Google.

Features:
- Text from JPEG, PNG, GIF and PDF files with Google Drive's OCR
- Files from your computer, or picked in your Google Drive with Google's file picker
- Single files and bulk processing of up to 20 files per run, with a clean stop before the time limit
- Invoice, receipt and business card fields saved to their own sheets
- Tables recognized in scans saved to a new sheet
- OCR language hint and safe text clean-up
- Optionally keep the converted Google Doc for long documents
- Text that looks like a formula is stored as text
- Access only to the Drive files you pick, not to your whole Drive
- History of recent operations (no email addresses) and per-spreadsheet settings

How to use:
1. Open Extensions > OCRExtract > Extract from Single File, choose an image or PDF from your computer, or click Pick file from Drive and choose it in Google's file picker, then click Extract Text.
2. Click Save to Sheet to add the text to the OCR_Results sheet.
3. For many files, open Bulk OCR Processing, select files from your computer or click Pick files from Drive and select several files in the picker (open a folder there to select the files in it), choose the document type and click Process All Files.
4. For invoices, receipts, business cards or tables, open Structured Data, pick the type and a file, check the fields and save them.
5. Set the language, clean-up, results sheet, batch size and other defaults in Settings.

OCRExtract is free and open source: https://github.com/Primus-Izzy/OCRExtract
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
