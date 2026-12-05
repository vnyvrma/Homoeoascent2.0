/**
 * HOMOEOASCENT 2.0 – 2026 | Google Apps Script Backend
 * 1. Saves generated certificate PDFs into separate Google Drive folders
 *    based on Participant Category: Student, Intern, or Practitioner.
 * 2. Automatically logs every participant who claims a certificate into a
 *    Google Sheet (Timestamp, Full Name, Email, Category, PDF File Name, Drive PDF Link).
 *
 * ============================================================================
 * MANDATORY 3-STEP SETUP:
 * ============================================================================
 * 1. Optional: Paste your 3 Google Drive Folder IDs (or full Folder URLs) in
 *    DEFAULT_FOLDERS below (or inside DRIVE_CONFIG in index.html).
 *    Optional: Paste a Google Sheet ID or URL in SPREADSHEET_ID_OR_URL below.
 *    (If left as placeholder, the script will AUTOMATICALLY create a Google
 *    Sheet named "HOMOEOASCENT 2.0 - Certificate Claims Log" in your Google
 *    Drive and keep appending every claim to it!)
 * 2. CRITICAL: In the Apps Script toolbar at the top, select
 *    `testAndAuthorizeDrive` from the function dropdown and click "Run".
 *    -> Click "Review permissions" -> Choose your Google Account ->
 *       Click "Advanced" -> "Go to Untitled project (unsafe)" -> "Allow".
 * 3. Click "Deploy" -> "New deployment" (or "Manage deployments" -> Edit ->
 *    Version: "New version" if updating an existing deployment!):
 *    - Select type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 *    - Click Deploy and copy the `/exec` Web App URL into `DRIVE_CONFIG.webAppUrl`
 *      inside `index.html`.
 */

var DEFAULT_FOLDERS = {
  "Student": "PASTE_STUDENT_GOOGLE_DRIVE_FOLDER_ID_OR_URL_HERE",
  "Intern": "PASTE_INTERN_GOOGLE_DRIVE_FOLDER_ID_OR_URL_HERE",
  "Practitioner": "PASTE_PRACTITIONER_GOOGLE_DRIVE_FOLDER_ID_OR_URL_HERE"
};

// Paste your Google Sheet ID or full URL here, OR leave as-is and the script
// will automatically create "HOMOEOASCENT 2.0 - Certificate Claims Log" in your Drive!
var SPREADSHEET_ID_OR_URL = "PASTE_GOOGLE_SHEET_ID_OR_URL_HERE";

function extractGoogleId(input) {
  if (!input) return "";
  var str = String(input).trim();
  if (!str || str.indexOf("PASTE_") !== -1 || str.indexOf("YOUR_") !== -1) {
    return "";
  }
  var folderMatch = str.match(/folders\/([a-zA-Z0-9_-]{15,})/);
  if (folderMatch && folderMatch[1]) return folderMatch[1];
  var sheetMatch = str.match(/spreadsheets\/d\/([a-zA-Z0-9_-]{15,})/);
  if (sheetMatch && sheetMatch[1]) return sheetMatch[1];
  var idParamMatch = str.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  if (idParamMatch && idParamMatch[1]) return idParamMatch[1];
  var rawMatch = str.match(/[-\w]{25,}/);
  return rawMatch ? rawMatch[0] : str;
}

function getTargetFolder(category, clientFolderId) {
  var safeCategory = ["Student", "Intern", "Practitioner"].indexOf(category) !== -1
    ? category
    : "Student";

  var folderId = extractGoogleId(clientFolderId) || extractGoogleId(DEFAULT_FOLDERS[safeCategory]);
  if (folderId) {
    try {
      return DriveApp.getFolderById(folderId);
    } catch (err) {
      Logger.log("Folder ID lookup failed for " + folderId + ", falling back to auto-folder: " + err);
    }
  }

  var fallbackName = "HOMOEOASCENT_2.0_2026_" + safeCategory;
  var existing = DriveApp.getFoldersByName(fallbackName);
  if (existing.hasNext()) {
    return existing.next();
  }
  return DriveApp.createFolder(fallbackName);
}

/**
 * Gets or automatically creates the Google Sheet that collects every participant's
 * Full Name, Email, Category, Timestamp, and Drive PDF Link.
 */
function getOrCreateClaimsSheet(clientSheetId) {
  var sheetId = extractGoogleId(clientSheetId) || extractGoogleId(SPREADSHEET_ID_OR_URL);
  var ss = null;

  // 1. If the script is bound to a Google Sheet (Extensions -> Apps Script), use it automatically
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {}

  // 2. Otherwise, open by configured Sheet ID
  if (!ss && sheetId) {
    try {
      ss = SpreadsheetApp.openById(sheetId);
    } catch (e) {
      Logger.log("Could not open configured sheet ID: " + e);
    }
  }

  // 3. Otherwise, check if we already auto-created one and saved its ID in ScriptProperties
  if (!ss) {
    var props = PropertiesService.getScriptProperties();
    var savedId = props.getProperty("AUTO_CLAIMS_SHEET_ID");
    if (savedId) {
      try {
        ss = SpreadsheetApp.openById(savedId);
      } catch (e) {}
    }
    if (!ss) {
      ss = SpreadsheetApp.create("HOMOEOASCENT 2.0 - Certificate Claims Log");
      props.setProperty("AUTO_CLAIMS_SHEET_ID", ss.getId());
    }
  }

  // Ensure headers exist on the first sheet
  var sheet = ss.getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "Timestamp (IST)",
      "Full Name",
      "Email",
      "Participant Category",
      "Certificate File Name",
      "Google Drive PDF Link"
    ]);
    sheet.getRange(1, 1, 1, 6).setFontWeight("bold");
  }

  // Also ensure category-specific tabs exist (All Claims, Student, Intern, Practitioner)
  return { ss: ss, mainSheet: sheet };
}

function logClaimToSheet(data, category, file) {
  var info = getOrCreateClaimsSheet(data.spreadsheetId);
  var ss = info.ss;
  var mainSheet = info.mainSheet;

  var istTime = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd HH:mm:ss");
  var fileUrl = file ? file.getUrl() : "";
  var fileName = file ? file.getName() : (data.fileName || "");

  var row = [
    istTime,
    data.fullName || "",
    data.email || "",
    category,
    fileName,
    fileUrl
  ];

  // Append to main log tab
  mainSheet.appendRow(row);

  // Also append to category-specific tab ("Student", "Intern", or "Practitioner")
  var catSheet = ss.getSheetByName(category);
  if (!catSheet) {
    catSheet = ss.insertSheet(category);
    catSheet.appendRow([
      "Timestamp (IST)",
      "Full Name",
      "Email",
      "Participant Category",
      "Certificate File Name",
      "Google Drive PDF Link"
    ]);
    catSheet.getRange(1, 1, 1, 6).setFontWeight("bold");
  }
  catSheet.appendRow(row);

  return ss.getUrl();
}

/**
 * Select `testAndAuthorizeDrive` in the Apps Script top bar and click "Run" ONCE!
 * This grants both Google Drive and Google Sheets permissions and prints the
 * URL of your Certificate Claims Log Google Sheet in the Execution Log.
 */
function testAndAuthorizeDrive() {
  var categories = ["Student", "Intern", "Practitioner"];
  for (var i = 0; i < categories.length; i++) {
    var cat = categories[i];
    var folder = getTargetFolder(cat, "");
    Logger.log("Verified Drive folder for [" + cat + "]: " + folder.getName() + " (ID: " + folder.getId() + ")");
  }
  var sheetInfo = getOrCreateClaimsSheet("");
  Logger.log("Verified Certificate Claims Google Sheet: " + sheetInfo.ss.getName() + " -> URL: " + sheetInfo.ss.getUrl());
}

function doPost(e) {
  try {
    var rawContents = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var data = JSON.parse(rawContents);

    var category = data.category || "Student";
    if (["Student", "Intern", "Practitioner"].indexOf(category) === -1) {
      category = "Student";
    }

    var folder = getTargetFolder(category, data.folderId);
    var cleanBase64 = String(data.pdfBase64 || "").replace(/^data:application\/pdf;[^,]*,/, "");
    var pdfBytes = Utilities.base64Decode(cleanBase64);
    var fileName = data.fileName || ("HOMOEOASCENT_2.0_2026_" + category + "_" + (data.fullName || "Participant") + ".pdf");
    var blob = Utilities.newBlob(pdfBytes, "application/pdf", fileName);
    var file = folder.createFile(blob);

    file.setDescription(
      "Event: HOMOEOASCENT 2.0 - 2026 | Name: " + (data.fullName || "") +
      " | Email: " + (data.email || "") +
      " | Category: " + category
    );

    // Log the participant's Name, Email, Category, Timestamp, and PDF link to Google Sheets
    var sheetUrl = logClaimToSheet(data, category, file);

    return ContentService.createTextOutput(JSON.stringify({
      status: "ok",
      fileId: file.getId(),
      fileName: file.getName(),
      category: category,
      folderName: folder.getName(),
      sheetUrl: sheetUrl
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
