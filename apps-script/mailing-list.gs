/**
 * jai.dance mailing list → Google Sheet
 *
 * Setup:
 * 1. Create a Google Sheet and put its ID in SPREADSHEET_ID below.
 * 2. Create an Apps Script project (script.google.com), paste this whole file, and save.
 * 3. Deploy → New deployment → type "Web app".
 *      Execute as: Me
 *      Who has access: Anyone
 *    Click Deploy, approve the permissions, and copy the Web app URL (ends in /exec).
 * 4. Paste that URL into MAILING_LIST_URL in index.html.
 *
 * Each sign-up becomes one row in the "Signups" tab.
 * Class feedback from jai.dance/feedback (requests with kind: "feedback") goes to the "Feedback" tab.
 *
 * After changing this file: in Apps Script, Deploy → Manage deployments → edit (pencil) →
 * Version: "New version" → Deploy. The web app URL stays the same.
 */

const SPREADSHEET_ID = "1aJMnd8_Yg443xAMR1l9b6sxUNLVpxEIW9EzvFrzWjMY"; // "jai.dance mailing list"
const SHEET_NAME = "Signups";
const HEADERS = ["Signed up", "Name", "Email", "Based in", "Dance level"];
const LEVELS = ["New to dance", "Beginner", "Intermediate", "Advanced"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || "{}");
    // Spam trap: the hidden "website" field is only ever filled in by bots.
    if (d.website) return ContentService.createTextOutput("ok");
    if (d.kind === "feedback") return saveFeedback(d);
    return saveSignup(d);
  } finally {
    lock.releaseLock();
  }
}

function saveSignup(d) {
  const name = clean(d.name, 100);
  const email = clean(d.email, 200);
  const city = clean(d.city, 100);
  const level = LEVELS.indexOf(d.level) >= 0 ? d.level : "";

  if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return ContentService.createTextOutput("invalid");
  }

  const sheet = getSheet();
  // Skip duplicates. Existing rows are never changed, so nobody can
  // overwrite someone else's details just by typing their email.
  const emails = sheet.getRange(2, 3, Math.max(sheet.getLastRow() - 1, 1), 1).getValues().flat()
    .map(function (v) { return String(v).toLowerCase(); });
  if (sheet.getLastRow() > 1 && emails.indexOf(email.toLowerCase()) >= 0) {
    return ContentService.createTextOutput("ok");
  }
  sheet.appendRow([new Date(), name, email, city, level]);
  return ContentService.createTextOutput("ok");
}

// Class feedback from jai.dance/feedback → "Feedback" tab.
const FEEDBACK_SHEET = "Feedback";
const FEEDBACK_HEADERS = ["Submitted", "Class", "Overall (1-5)", "Pace", "Liked most", "Change next time",
  "Level wanted next", "Come again?", "Anything else", "Name", "Email", "Joined mailing list"];

function saveFeedback(d) {
  const oneOf = function (v, list) { return list.indexOf(v) >= 0 ? v : ""; };
  // Every question is optional, but skip completely empty submissions.
  const rating = oneOf(String(d.rating), ["1", "2", "3", "4", "5"]);
  if (!rating && !d.pace && !d.level && !d.again && !clean(d.liked, 1) && !clean(d.change, 1) && !clean(d.other, 1)) {
    return ContentService.createTextOutput("invalid");
  }
  let email = clean(d.email, 200);
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) email = "";
  const name = clean(d.name, 100);
  const optin = !!d.optin && !!name && !!email;

  const sheet = getTab(FEEDBACK_SHEET, FEEDBACK_HEADERS);
  sheet.appendRow([
    new Date(),
    clean(d.className, 100),
    rating ? Number(rating) : "",
    oneOf(d.pace, ["Too slow", "About right", "Too fast"]),
    clean(d.liked, 2000),
    clean(d.change, 2000),
    oneOf(d.level, ["Beginner", "Intermediate", "Mixed levels"]),
    oneOf(d.again, ["Yes", "Maybe", "No"]),
    clean(d.other, 2000),
    name,
    email,
    optin ? "Yes" : ""
  ]);
  // "Add me to the mailing list" → also save to Signups (duplicates are skipped there).
  if (optin) saveSignup({name: name, email: email});
  return ContentService.createTextOutput("ok");
}

function getTab(tabName, headers) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) sheet = ss.insertSheet(tabName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  }
  return sheet;
}

function getSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
  }
  return sheet;
}

// Trim, cap length, and stop spreadsheet formula injection (=, +, -, @).
function clean(v, max) {
  let s = String(v == null ? "" : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

// Run once from the editor to create the "Signups" and "Feedback" tabs and approve permissions.
function setup() {
  getSheet();
  getTab(FEEDBACK_SHEET, FEEDBACK_HEADERS);
}
