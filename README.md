CITY LINE 3.0 — GitHub Pages + Google Apps Script + Google Sheets
===============================================================

WHAT THIS SYSTEM DOES
- Internal ticketing POS for HKD / RMB cash collection.
- Events, sessions and ticket types management.
- Individual ticket IDs, printable CODE 128 one-dimensional barcodes, and emailed tickets with embedded Code 128 barcode images.
- Entry validation using a USB / wired / wireless 1D barcode scanner in keyboard-wedge mode.
- Ticket lookup and reprint, ticket email delivery.
- Staff accounts and role permissions (ADMIN / STAFF / GATE).
- Partial refunds for tickets that have not been used.
- Cash shift opening and closing, separately counting HKD and RMB.
- Daily dashboard, audit log and CSV export.

IMPORTANT SCANNER SETUP
The entrance scanner is a ONE-DIMENSIONAL barcode scanner, not a QR camera scanner.
The printed ticket uses CODE 128. Configure the scanner as USB HID / keyboard mode and set its suffix to ENTER (CR or CR+LF). Click the scan input field, scan the barcode, and the page submits the ticket automatically.
The scanner must be able to read Code 128. Confirm the scanner supports this symbology before deployment.

FILES
- index.html: GitHub Pages frontend.
- Code.gs: Google Apps Script backend.

INSTALL / UPDATE
1. Back up the current Google Spreadsheet and Apps Script project before replacing anything.
2. Open the Google Spreadsheet used by the current system.
3. Open Extensions > Apps Script. Replace the old Code.gs with this package's Code.gs and save.
4. Run setup() from the Apps Script editor. Approve the requested Google Sheets and script properties permissions. setup() migrates column order by header name, adds missing columns, and preserves existing data rows. Existing staff with no password-change flag will be required to change their password at next login. If this is a brand-new spreadsheet with no staff, setup() creates a one-time administrator bootstrap code; copy it from the execution result / execution log and keep it secret.
5. Deploy > Manage deployments > Edit the existing Web App deployment > select New version > Deploy.
6. Keep the Web App deployment URL matching API_URL near the top of index.html. The package retains the previously configured URL. If you create a new deployment, update API_URL with the new /exec URL.
7. Replace the GitHub repository's index.html with this index.html, commit and push. Wait for GitHub Pages to publish.
8. Open the GitHub Pages site. If no staff account exists, the page displays the first-admin setup screen. Paste the one-time bootstrap code returned by setup(), then create a unique administrator username and strong password. The code can only be used once; there is no public default password.
9. Log in, open System Settings and set the correct RMB-to-HKD operational rate before taking payments.
10. Create an event, at least one session and at least one ticket type. Test with a low-value test transaction before opening sales.

ROLE PERMISSIONS
- ADMIN: all functions, staff management, exchange rate, refunds and reports.
- STAFF: POS sales, ticket lookup, email and cash shifts.
- GATE: entry validation and ticket lookup.
All accounts should use unique passwords. New staff are forced to change their initial password on first login.

PAYMENT / CASH HANDLING
The backend ignores any exchange rate sent by the browser. The current administrator-configured exchange rate is read on the server and saved with each transaction. For RMB payment, the due amount is rounded up to the nearest RMB cent and change is returned in RMB. For HKD payment, change is in HKD. The cashier shift counts HKD and RMB separately.
This package records cash transactions only; it does not connect to a bank, card terminal, FPS, Alipay, WeChat Pay or payment gateway.
Refunds mark selected unused tickets as cancelled and create refund records. The package does not transfer money back to a customer's bank/card automatically; staff must perform the actual cash refund outside this system and record it here.

DEPLOYMENT / SECURITY NOTES
- Restrict access to the GitHub Pages URL and Apps Script Web App as appropriate for your operation. A public GitHub Pages URL is not private merely because the login screen exists.
- Apps Script Web App execution/access settings affect who can call the API. Configure them deliberately and test from a non-owner account. The backend enforces account roles and sessions, but Apps Script deployment access is still part of the security boundary.
- Do not share the spreadsheet with employees unless necessary. Staff should use the website, not edit the raw spreadsheet.
- Keep a backup of the spreadsheet before upgrades.
- Apps Script and Google Sheets have execution quotas and concurrency limits. This is suitable for a small/medium operation after load testing, not guaranteed high-volume enterprise ticketing.
- The frontend uses JsBarcode from jsDelivr to render Code 128 for printing. Internet access is needed when loading the ticket-printing library.
- Browser cross-origin behavior can vary for Apps Script. If the browser reports CORS or redirect errors, deployment settings or a server-side proxy may be required. Do not switch to fetch mode no-cors; its response cannot be read.

TEST CHECKLIST BEFORE REAL USE
[ ] Run setup() and confirm all tabs exist.
[ ] Create first ADMIN account and verify login.
[ ] Create one STAFF and one GATE account; verify their page permissions.
[ ] Create event, session and ticket type.
[ ] Open a cash shift with test opening balances.
[ ] Sell a test ticket in HKD and another in RMB; verify amount and change.
[ ] Print the ticket and scan the Code 128 barcode with the actual 1D scanner.
[ ] Scan the same ticket again; the second scan must be rejected as already used.
[ ] Search and reprint a ticket as STAFF.
[ ] Refund an unused ticket; verify it becomes CANCELLED and cannot enter.
[ ] Close the cash shift and compare expected and counted balances.
[ ] Export the CSV and reconcile with the spreadsheet.
[ ] Test on the actual iPad / gate computer, browser, printer and scanner.

VERSION
CITY LINE 3.0 — prepared as a source-code upgrade. It has not been deployed into your Google/GitHub accounts or tested against your live spreadsheet and physical devices. Complete the checklist before live operation.
