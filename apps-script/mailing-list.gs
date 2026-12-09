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
// Columns follow the order of the questions on the form.
const FEEDBACK_SHEET = "Feedback";
const FEEDBACK_HEADERS = ["Submitted", "Name", "Email", "Class", "Overall (1-5)", "Liked most",
  "Change next time", "Come again?", "Level interested in", "Anything else"];

function saveFeedback(d) {
  const oneOf = function (v, list) { return list.indexOf(v) >= 0 ? v : ""; };
  // Every question is optional, but skip completely empty submissions.
  const rating = oneOf(String(d.rating), ["1", "2", "3", "4", "5"]);
  const again = oneOf(d.again, ["Yes", "Maybe", "No"]);
  if (!rating && !again && !d.level && !clean(d.liked, 1) && !clean(d.change, 1) && !clean(d.other, 1)) {
    return ContentService.createTextOutput("invalid");
  }
  let email = clean(d.email, 200);
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) email = "";

  const sheet = getTab(FEEDBACK_SHEET, FEEDBACK_HEADERS);
  sheet.appendRow([
    new Date(),
    clean(d.name, 100),
    email,
    clean(d.className, 100),
    rating ? Number(rating) : "",
    clean(d.liked, 2000),
    clean(d.change, 2000),
    again,
    oneOf(d.level, ["Beginner", "Intermediate", "Mixed levels"]),
    clean(d.other, 2000)
  ]);
  return ContentService.createTextOutput("ok");
}

// One-time: rearrange the Feedback tab to FEEDBACK_HEADERS, keeping every existing answer.
// Columns that are no longer on the form (Pace, Joined mailing list) are dropped only if empty;
// if they hold answers, they're kept at the end so nothing is lost.
function migrateFeedbackColumns() {
  const sheet = getTab(FEEDBACK_SHEET, FEEDBACK_HEADERS);
  const data = sheet.getDataRange().getValues();
  const old = data[0].map(String);
  const rename = {"Level wanted next": "Level interested in"};
  const idx = {};
  old.forEach(function (h, i) { idx[rename[h] || h] = i; });
  const extra = old.filter(function (h) {
    const key = rename[h] || h;
    if (FEEDBACK_HEADERS.indexOf(key) >= 0 || !h) return false;
    return data.slice(1).some(function (r) { return r[old.indexOf(h)] !== ""; });
  });
  const headers = FEEDBACK_HEADERS.concat(extra);
  const rows = data.slice(1).map(function (r) {
    return headers.map(function (h) { return idx[h] === undefined ? "" : r[idx[h]]; });
  });
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  if (rows.length) sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sheet.setFrozenRows(1);
  Logger.log("Columns: " + headers.join(" | ") + " — rows kept: " + rows.length);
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
