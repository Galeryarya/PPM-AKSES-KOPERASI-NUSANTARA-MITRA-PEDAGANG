# PPM AKSES

**Custom POS & Market Management System**

A Google Apps Script web application developed for Koperasi Nusantara Mitra Pedagang to support Sunday Morning market operations at Lembah Gajah Mada, Yogyakarta.

## Features

- Customer registration, search and transaction tracking
- Stall allocation and weekly duplicate-stall validation
- POS cart, cash and QRIS payment recording
- Transaction history, editing and deletion
- Dashboard and PDF reports
- Krisna Excel import with preview and customer mapping
- Optional local receipt printer integration
- Responsive desktop and mobile interface

## Technology

Google Apps Script, Google Sheets, HTML, CSS, JavaScript, Bootstrap, Font Awesome and SheetJS.

## Structure

| File | Responsibility |
|---|---|
| Code.gs | Web entry point and template includes |
| Database.gs | Configuration, sheet setup and cache |
| Auth.gs | Login and sessions |
| Services.gs | POS, customers, reports and import |
| Utils.gs | Shared helpers |
| Index.html | UI markup |
| Styles.html | CSS |
| Script.html | Browser logic |

## Setup (isolated demo only)

1. Create a new Google spreadsheet and Apps Script project. Copy the eight source files into the project, using their exact names.
2. In Project Settings > Script Properties set `SPREADSHEET_ID` to the new spreadsheet ID, `INITIAL_ADMIN_USERNAME` and `INITIAL_ADMIN_PASSWORD` (at least 12 characters).
3. Run `setupDatabase_` from the Apps Script editor and authorize it. Remove the initial password property after setup.
4. Deploy as a web app with restricted access for testing. Configure sample prices and a non-payment QR image in PENGATURAN as needed.
5. The optional printer bridge expects localhost:9100; its implementation is not included.

## Security and limitations

This is a portfolio copy, not a production deployment. No live database ID or default password is included. Data endpoints require session tokens; setup and internal helpers are not exposed via google.script.run. New demo accounts use a basic SHA-256 digest, not a production-grade password KDF. Existing plaintext accounts are not compatible without migration. Prices in the source are sample values, not verified current rates. QRIS recording is not payment gateway verification. Runtime and security testing in Google Apps Script are still required. Do not connect to live customer data. No original manifest or printer service was supplied.

## Developer

[Galeryarya](https://github.com/Galeryarya)
