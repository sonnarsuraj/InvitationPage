/**
 * Sushant & Ankita — RSVP collector (Google Apps Script)
 *
 * Every time a guest taps "Send RSVP" on the invitation, a new row is
 * added to the "RSVPs" tab of the Google Sheet this script is attached to.
 * A "Summary" tab shows the live headcount.
 *
 * ONE-TIME SETUP (about 3 minutes)
 * 1. Create a new Google Sheet (e.g. "Sushant & Ankita RSVPs").
 * 2. In the sheet: Extensions → Apps Script. Delete the sample code,
 *    paste this whole file, click Save.
 * 3. Click Deploy → New deployment → gear icon → "Web app".
 *      Description:     RSVP
 *      Execute as:      Me
 *      Who has access:  Anyone
 *    Click Deploy, then Authorize access and allow it with your Google account
 *    (if you see "Google hasn't verified this app": Advanced → Go to project).
 * 4. Copy the "Web app URL" (ends in /exec) and send it to be pasted into
 *    RSVP_ENDPOINT in index.html.
 *
 * If you change this code later, use Deploy → Manage deployments → Edit →
 * Version: New version, so the same URL keeps working.
 */

const SHEET_NAME   = "RSVPs";
const SUMMARY_NAME = "Summary";
const HEADERS = ["Submitted at", "Name", "Attendance", "Guests", "Email", "Message", "Page"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getRsvpSheet_();
    const p = (e && e.parameter) || {};
    const attending = String(p.attendance || "").toLowerCase().indexOf("attending") !== -1
                   && String(p.attendance || "").toLowerCase().indexOf("can't") === -1;

    sheet.appendRow([
      new Date(),
      clean_(p.name),
      clean_(p.attendance),
      attending ? Math.max(1, parseInt(p.guests, 10) || 1) : 0,
      clean_(p.email),
      clean_(p.message),
      clean_(p.page)
    ]);

    ensureSummary_();

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

/* Visiting the web-app URL in a browser shows this — handy to test the deploy. */
function doGet() {
  return ContentService.createTextOutput("RSVP collector is running ♡");
}

function getRsvpSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME, 0);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#f8d8c9");
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 180);
    sheet.setColumnWidth(6, 320);
  }
  return sheet;
}

function ensureSummary_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(SUMMARY_NAME)) { return; }
  const s = ss.insertSheet(SUMMARY_NAME);
  const r = "'" + SHEET_NAME + "'!";
  s.getRange("A1:B5").setValues([
    ["Total responses",    "=MAX(0,COUNTA(" + r + "B:B)-1)"],
    ["Attending (families)", "=COUNTIF(" + r + "C:C,\"Joyfully attending\")"],
    ["Not attending",      "=COUNTIF(" + r + "C:C,\"Sorry, can't attend\")"],
    ["Total guests coming", "=SUM(" + r + "D:D)"],
    ["Last updated",       "=MAX(" + r + "A:A)"]
  ]);
  s.getRange("A1:A5").setFontWeight("bold");
  s.getRange("B5").setNumberFormat("dd MMM yyyy, hh:mm");
  s.setColumnWidth(1, 200);
}

/* Prevent spreadsheet formula injection from guest input. */
function clean_(value) {
  const v = String(value == null ? "" : value).trim().slice(0, 1000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
