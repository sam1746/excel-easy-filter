# Excel Easy Filter — Mobile + Desktop PWA

A responsive browser app for filtering Excel workbooks on Android, iPhone, Windows and Mac. Excel data is read and filtered in the browser; it is not uploaded to a server.

## Features
- Open `.xlsx`, `.xls`, `.xlsm` and `.xlsb` workbooks (format support depends on the bundled SheetJS reader).
- Choose one worksheet or All sheets.
- Add multiple filters and combine with AND / OR.
- Preview matching rows.
- Download a new filtered `.xlsx` workbook.
- Download filter settings as a JSON file.
- Installable PWA; service worker caches the app and Excel reader for later offline use after the first successful online visit.

## Important
- First visit needs internet so the Excel-reading library can load and the app can be cached.
- To install as an app and share a single link, publish this folder to a static HTTPS host (for example GitHub Pages). The host serves only the app files; workbook data remains on each user's device.
- For local testing on a computer, run a local HTTP server from this folder: `py -m http.server 8000`, then open `http://localhost:8000`.
- For phone testing on the same Wi-Fi, use your computer's local IP address instead of localhost. PWA install requires HTTPS (localhost is allowed for local testing).
- All Sheets mode filters columns common to every worksheet. The preview shows the first selected worksheet; the downloaded workbook includes all selected sheets.
- Exported workbook contains cell values and headers; original Excel formatting, formulas, charts, macros and other workbook features are not preserved.
