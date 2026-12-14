/**
 * Google Apps Script backend for form submissions.
 * Saves name, email, phone to the "Responses" tab of the bound Google Sheet.
 *
 * Setup:
 * 1. Open a Google Sheet > Extensions > Apps Script.
 * 2. Paste this file as Code.gs and save.
 * 3. Deploy > New deployment > Type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web app URL (ends in /exec).
 */

const SHEET_NAME = "Responses";
const HEADERS = ["Timestamp", "Name", "Email", "Phone"];

/** Handles GET requests (used by the page's fetch call). */
function doGet(e) {
  return handleRequest_(e);
}

/** Handles POST requests (query params first, then a JSON or form body). */
function doPost(e) {
  return handleRequest_(e);
}

function handleRequest_(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = extractFields_(e);
    const name = data.name;
    const email = data.email;
    const phone = data.phone;

    if (!name && !email && !phone) {
      return jsonResponse_({ success: false, error: "No fields received" });
    }

    lock.waitLock(10000);
    const sheet = getOrCreateSheet_();
    sheet.appendRow([new Date(), name, email, phone]);

    return jsonResponse_({ success: true });
  } catch (err) {
    return jsonResponse_({ success: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

/**
 * Reads name, email, phone from query parameters first,
 * then falls back to postData (JSON body or form-encoded body).
 */
function extractFields_(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  let body = {};

  if (e && e.postData && e.postData.contents) {
    try {
      body = JSON.parse(e.postData.contents);
    } catch (jsonErr) {
      body = {};
      e.postData.contents.split("&").forEach(function (pair) {
        const parts = pair.split("=");
        if (parts.length === 2) {
          body[decodeURIComponent(parts[0].replace(/\+/g, " "))] =
            decodeURIComponent(parts[1].replace(/\+/g, " "));
        }
      });
    }
  }

  function pick(key) {
    const value = params[key] !== undefined ? params[key] : body[key];
    return String(value || "").trim();
  }

  return {
    name: pick("name"),
    email: pick("email"),
    phone: pick("phone")
  };
}

/** Returns the "Responses" sheet, creating it with bold headers if missing. */
function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet
      .getRange(1, 1, 1, HEADERS.length)
      .setValues([HEADERS])
      .setFontWeight("bold");
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/** Returns a JSON response: {success: true} or {success: false, ...}. */
function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
