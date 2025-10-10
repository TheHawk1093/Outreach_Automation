/*************************************
 *         CORE FUNCTIONALITY        *
 *************************************/
/**
 * copyDataToMasterSheet()
 * ------------------------------------------------
 * Combines company data from all valid subsheets into a central
 * "Mastersheet", updating existing records or appending new ones.
 *
 * HOW IT WORKS:
 * - Skips excluded sheets (e.g., Mastersheet, ORM, Rejected, etc.)
 * - For each subsheet:
 *    - Reads all company records.
 *    - For each row, matches company + HR name in master sheet:
 *        - If found, updates existing master row.
 *        - If not found, appends the new record to the master sheet.
 * - Relies on helper functions (see below).
 */

function copyDataToMasterSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ss.getSheetByName("Mastersheet");
  const excludedSheets = ["Mastersheet", "ORM", "Converted companies", "Rejected Companies"];

  // Get Master data structure
  const [masterData, masterHeaders] = getSheetDataAndHeaders(masterSheet);// Get data and headers from master
  const requiredHeaders = ["Company Name", "HR Name", "Status"]; // Key columns for matching

  const masterMap = createMasterMap(masterData);// Create lookup map (Company + HR Name as key)

  // Process all valid subsheets
  getValidSubsheets(ss, excludedSheets).forEach(sheet => {
    const sheetName = sheet.getName();
    const [sheetData, sheetHeaders] = getSheetDataAndHeaders(sheet);
    
    // Get column indexes
    const companyCol = sheetHeaders.indexOf("Company Name");
    const hrCol = sheetHeaders.indexOf("HR Name");
    const statusCol = sheetHeaders.indexOf("Status");

    sheetData.slice(1).forEach(row => {
      const company = row[companyCol] || "";
      const hrName = row[hrCol] || "";
      const status = row[statusCol] || "";
      const key = `${company.toLowerCase()}|${hrName.toLowerCase()}`;  // Unique key for map lookup

      if (masterMap.has(key)) {
        // Update existing row
        const masterRow = masterMap.get(key);
        updateMasterRow(masterSheet, masterRow, sheetName, status); // Update existing row in master
      } else {
        // Add new row with all columns
        const newRow = constructNewRow(sheetName, row, sheetHeaders, masterHeaders); // Create new row
        masterSheet.appendRow(newRow); // Append new row to master sheet
      }
    });
  });
}

/*************************************
 *           HELPER FUNCTIONS        *
 *************************************/

 /** --- FUNCTION OVERVIEW ---
 *
 * 1. getSheetDataAndHeaders(sheet)
 *    - Reads all rows from a given sheet and splits them into:
 *        a) full data array
 *        b) trimmed header names array
 *
 * 2. getValidSubsheets(ss, excludedSheets)
 *    - Filters spreadsheet tabs and returns only those:
 *        a) not listed in excludedSheets
 *        b) containing required headers: "Company Name", "HR Name", "Status"
 * 3. createMasterMap(masterData)
 *    - Builds a Map for quick lookup of existing companies in master sheet
 *    - Key format: "companyName|hrName" (lowercased)
 *    - Value: { row: rowNumber, status: <status value from master sheet> }
 *
 * 4. updateMasterRow(masterSheet, masterRow, sheetName, newStatus)
 *    - Updates PoC name or Status in an existing master sheet row if changed
 *
 * 5. constructNewRow(sheetName, row, sheetHeaders, masterHeaders)
 *    - Builds a correctly ordered master sheet row from a PoC sheet row
 *    - Matches data values by header names to place them in correct columns
*/

function getSheetDataAndHeaders(sheet) {
  const dataRange = sheet.getDataRange();
  return [
    dataRange.getValues(),
    dataRange.getValues()[0].map(h => h.trim()) // Trim headers
  ];
}

// Function to filter subsheets that are valid and not excluded
function getValidSubsheets(ss, excludedSheets) {
  return ss.getSheets().filter(sheet => {
    const name = sheet.getName();
    if (excludedSheets.includes(name)) return false;
    const headers = getSheetDataAndHeaders(sheet)[1];
    return headers.includes("Company Name") && 
           headers.includes("HR Name") && 
           headers.includes("Status");
  });
}

// Create map of existing companies in master sheet for lookup
function createMasterMap(masterData) {
  const map = new Map();
  masterData.forEach((row, index) => {
    const company = (row[1] || "").toString().toLowerCase(); // Company Name column
    const hrName = (row[4] || "").toString().toLowerCase();  // HR Name column
    map.set(`${company}|${hrName}`, {row: index + 1, status: row[10]});
  });
  return map;
}

// Update existing row in master sheet if PoC or Status changed
function updateMasterRow(masterSheet, masterRow, sheetName, newStatus) {
  const updates = [];
  const currentPoc = masterSheet.getRange(masterRow.row, 1).getValue();
  const currentStatus = masterSheet.getRange(masterRow.row, 11).getValue();

  if (currentPoc !== sheetName) {
    masterSheet.getRange(masterRow.row, 1).setValue(sheetName);// Update PoC Name if sheet renamed
  }

  if (currentStatus !== newStatus) {
    masterSheet.getRange(masterRow.row, 11).setValue(newStatus);// Update Status if changed
  }
}

// Construct a new row to be inserted into master sheet
function constructNewRow(sheetName, row, sheetHeaders, masterHeaders) {
  const newRow = new Array(masterHeaders.length).fill("");
  newRow[0] = sheetName; // PoC Name
  
  // Map columns based on headers
  masterHeaders.slice(1).forEach((header, index) => {
    const colIndex = sheetHeaders.indexOf(header);
    if (colIndex > -1 && row[colIndex]) {
      newRow[index + 1] = row[colIndex]; // Match value by header
    }
  });
  
  return newRow;
}

/*************************************
 *         TRIGGER SETUP             *
 *************************************/
/** 1. onEdit(e)
 *    - Triggered whenever a cell is edited.
 *    - If the edited sheet is not in `excludedSheets`, runs copyDataToMasterSheet().
 *
 * 2. onOpen()
 *    - Adds a "Sync Data" menu to the Spreadsheet UI to run copyDataToMasterSheet() manually.
 // Automatically update master sheet when sub-sheet is edited
 */
function onEdit(e) {
  const excludedSheets = ["Mastersheet", "ORM", "Converted companies", "Rejected Companies"];
  const sheet = e.source.getActiveSheet();
  
  if (!excludedSheets.includes(sheet.getName())) {
    copyDataToMasterSheet();
  }
}

// Add menu option to sync data manually
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Sync Data')
    .addItem('Update Mastersheet Now', 'copyDataToMasterSheet')
    .addToUi();
}