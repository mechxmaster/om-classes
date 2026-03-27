// ============================================================
// OM CLASSES — Google Apps Script Backend (Code.gs)
// ============================================================
//
// HOW TO SET UP:
// 1. Go to https://script.google.com
// 2. Create a new project (or open your existing one)
// 3. DELETE all existing code in Code.gs
// 4. PASTE this entire code into Code.gs
// 5. Click the floppy disk icon (💾) to save
// 6. Click "Deploy" → "New deployment"
// 7. Select type: "Web app"
// 8. Set:
//    - Description: "OM Classes Backend"
//    - Execute as: "Me"
//    - Who has access: "Anyone"
// 9. Click "Deploy"
// 10. Copy the Web App URL and paste it in index.html (API_URL)
//
// IMPORTANT: If you already have a deployment, click
// "Deploy" → "Manage deployments" → Edit (pencil icon) →
// Version: "New version" → Click "Deploy"
//
// Make sure your Google Sheet has been opened at least once
// before deploying. The script will auto-create sheets named
// "Students", "Results", and "Fees" if they don't exist.
// ============================================================

function doPost(e) {
  // Lock to prevent concurrent writes
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = data.sheet || "Students";

    // Get or create the sheet
    var ws = ss.getSheetByName(sheetName);
    if (!ws) {
      ws = ss.insertSheet(sheetName);

      // Add headers based on sheet type
      if (sheetName === "Students") {
        ws.appendRow(["Name", "Standard", "Roll Number", "Date Added"]);
      } else if (sheetName === "Results") {
        ws.appendRow(["Name", "Standard", "Maths", "Science", "Social Studies", "Hindi", "Marathi", "English", "Date Added"]);
      } else if (sheetName === "Fees") {
        ws.appendRow(["Name", "Standard", "Amount", "Status", "Payment Date", "Date Added"]);
      }

      // Make headers bold
      ws.getRange(1, 1, 1, ws.getLastColumn()).setFontWeight("bold");
    }

    // Add headers if sheet exists but is empty
    if (ws.getLastRow() === 0) {
      if (sheetName === "Students") {
        ws.appendRow(["Name", "Standard", "Roll Number", "Date Added"]);
      } else if (sheetName === "Results") {
        ws.appendRow(["Name", "Standard", "Maths", "Science", "Social Studies", "Hindi", "Marathi", "English", "Date Added"]);
      } else if (sheetName === "Fees") {
        ws.appendRow(["Name", "Standard", "Amount", "Status", "Payment Date", "Date Added"]);
      }
      ws.getRange(1, 1, 1, ws.getLastColumn()).setFontWeight("bold");
    }

    var timestamp = new Date().toLocaleString("en-IN");

    // Append data based on sheet type
    if (sheetName === "Students") {
      ws.appendRow([data.name, data.std, data.roll, timestamp]);
    } else if (sheetName === "Results") {
      ws.appendRow([
        data.name,
        data.std,
        data.m || "",
        data.s || "",
        data.ss || "",
        data.h || "",
        data.mar || "",
        data.e || "",
        timestamp
      ]);
    } else if (sheetName === "Fees") {
      ws.appendRow([
        data.name,
        data.std,
        data.amount,
        data.status,
        data.date,
        timestamp
      ]);
    }

    // Auto-sort sheet by Standard (Column 2) 
    sortSheet(ws);

    lock.releaseLock();

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success", message: "Data saved successfully!" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    lock.releaseLock();
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: "running", message: "OM Classes Backend is active!" }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Sorts the sheet by Standard (numerical) and Roll Number/Name
 */
function sortSheet(sheet) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow <= 1) return; // Nothing to sort if only header or empty

  // Get range excluding header
  var range = sheet.getRange(2, 1, lastRow - 1, lastCol);
  
  // Sort by Column 2 (Standard) ascending
  // Secondary sort by Column 1 (Name) or Column 3 (Roll No) depending on sheet
  var sheetName = sheet.getName();
  if (sheetName === "Students") {
    range.sort([
      {column: 2, ascending: true}, // Standard
      {column: 3, ascending: true}  // Roll Number
    ]);
  } else {
    range.sort([
      {column: 2, ascending: true}, // Standard
      {column: 1, ascending: true}  // Name
    ]);
  }
}
