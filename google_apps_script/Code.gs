/**
 * CCF Phil Vassar 2026 – Google Sheets Order Logger
 * ─────────────────────────────────────────────────
 * Deploy this file as a Google Apps Script Web App:
 *
 *  1. Go to script.google.com → New project → paste this code
 *  2. Click Deploy → New deployment → Type: Web app
 *  3. Execute as: Me
 *     Who has access: Anyone
 *  4. Copy the deployment URL into the widget's CCF_SHEETS_URL setting
 *
 * Each completed ticket purchase will:
 *  • Save the ticket PDF to a Google Drive folder ("CCF Phil Vassar 2026 – Ticket PDFs")
 *  • Append an order row to the first sheet of the spreadsheet below
 *  • Store a clickable Drive link to the PDF in column S
 *
 * Staff workflow:
 *  1. Open the sheet → find the new order row
 *  2. Click the "📄 Download" link in column S to get the ticket PDF
 *  3. Forward the PDF to the customer's email (column E)
 *  4. Set column T ("Conf. Email Sent") to Yes
 */

// ── CONFIGURATION ────────────────────────────────────────────────────────────

var SPREADSHEET_ID     = '1bkbrFNo60RAOUDFH2PYYwS_6Vhft66-kJRW3bj8wIb0';
var TICKETS_FOLDER_NAME = 'CCF Phil Vassar 2026 – Ticket PDFs';

// ── COLUMN HEADERS (matches buildRow() order exactly) ────────────────────────

var HEADERS = [
  'Timestamp',          // A
  'Order #',            // B
  'First Name',         // C
  'Last Name',          // D
  'Email',              // E  ← staff emails the PDF to this address
  'Phone',              // F
  'Organization',       // G
  'Street Address',     // H
  'City',               // I
  'State',              // J
  'ZIP',                // K
  'Qty',                // L
  'Ticket Total',       // M
  'Processing Fee',     // N
  'Order Total',        // O
  'Payment Method',     // P
  'Payment / Txn ID',   // Q
  'M&G Eligible',       // R  (purchased by July 31?)
  'Ticket PDF',         // S  ← clickable Drive link
  'Conf. Email Sent',   // T  ← staff manually marks Yes after emailing
  'Staff Notes'         // U
];

// ── HTTP HANDLERS ─────────────────────────────────────────────────────────────

/** Simple health-check for the deployment URL. */
function doGet() {
  return ContentService.createTextOutput('CCF Ticket Sheet – online');
}

/**
 * Receives a JSON POST body from the widget:
 * {
 *   orderNumber, firstName, lastName, email, phone, organization?,
 *   address, city, state, zip, quantity,
 *   ticketTotal, processingFee, orderTotal,
 *   paymentMethod, paymentId,
 *   meetGreetEligible,   // boolean
 *   purchaseDate,        // ISO string
 *   pdfBase64            // base64-encoded PDF string (no data: prefix)
 * }
 */
function doPost(e) {
  try {
    var data   = JSON.parse(e.postData.contents);
    var result = processOrder(data);
    return jsonResponse({ ok: true, result: result });
  } catch (err) {
    Logger.log('doPost error: ' + err);
    return jsonResponse({ ok: false, error: err.toString() });
  }
}

// ── CORE LOGIC ────────────────────────────────────────────────────────────────

function processOrder(data) {
  var sheet  = getOrInitSheet();
  var pdfUrl = savePdfToDrive(data);
  var row    = buildRow(data, pdfUrl);

  sheet.appendRow(row);

  // Auto-resize on the very first data row (row 2)
  if (sheet.getLastRow() === 2) {
    sheet.autoResizeColumns(1, HEADERS.length);
  }

  return { rowNumber: sheet.getLastRow(), pdfUrl: pdfUrl };
}

/**
 * Decodes the base64 PDF, saves it to the Drive folder, makes it
 * shareable via link, and returns the public view URL.
 * Returns '' if no PDF was provided or if saving fails.
 */
function savePdfToDrive(data) {
  if (!data.pdfBase64 || data.pdfBase64.length === 0) return '';

  try {
    var bytes  = Utilities.base64Decode(data.pdfBase64);
    var blob   = Utilities.newBlob(
      bytes,
      'application/pdf',
      'Ticket-' + (data.orderNumber || 'unknown') + '.pdf'
    );
    var folder = getOrCreateFolder(TICKETS_FOLDER_NAME);
    var file   = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return 'https://drive.google.com/file/d/' + file.getId() + '/view';
  } catch (err) {
    Logger.log('savePdfToDrive error: ' + err);
    return '';
  }
}

/** Build the spreadsheet row array in the same order as HEADERS. */
function buildRow(d, pdfUrl) {
  return [
    new Date(),                                                  // A  Timestamp
    d.orderNumber      || '',                                    // B  Order #
    d.firstName        || '',                                    // C  First Name
    d.lastName         || '',                                    // D  Last Name
    d.email            || '',                                    // E  Email
    d.phone            || '',                                    // F  Phone
    d.organization     || '',                                    // G  Organization
    d.address          || '',                                    // H  Street Address
    d.city             || '',                                    // I  City
    d.state            || '',                                    // J  State
    d.zip              || '',                                    // K  ZIP
    Number(d.quantity) || 0,                                     // L  Qty
    d.ticketTotal      || '',                                    // M  Ticket Total
    d.processingFee    || '',                                    // N  Processing Fee
    d.orderTotal       || '',                                    // O  Order Total
    d.paymentMethod    || '',                                    // P  Payment Method
    d.paymentId        || '',                                    // Q  Payment / Txn ID
    d.meetGreetEligible ? 'Yes' : 'No',                          // R  M&G Eligible
    pdfUrl                                                       // S  Ticket PDF
      ? '=HYPERLINK("' + pdfUrl + '","📄 Download")'
      : 'Not available',
    'No',                                                        // T  Conf. Email Sent
    ''                                                           // U  Staff Notes
  ];
}

// ── SHEET BOOTSTRAP ───────────────────────────────────────────────────────────

/** Open the spreadsheet, create/style the header row if the sheet is empty. */
function getOrInitSheet() {
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheets()[0];

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);

    var hdrRange = sheet.getRange(1, 1, 1, HEADERS.length);
    hdrRange.setFontWeight('bold');
    hdrRange.setBackground('#1a4b8c');   // CCF navy
    hdrRange.setFontColor('#ffffff');
    hdrRange.setHorizontalAlignment('center');

    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, HEADERS.length);
  }

  return sheet;
}

// ── DRIVE HELPERS ─────────────────────────────────────────────────────────────

function getOrCreateFolder(name) {
  var it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

// ── RESPONSE HELPER ───────────────────────────────────────────────────────────

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
