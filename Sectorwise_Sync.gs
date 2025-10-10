/**
 * splitCompaniesBySector()
 * ------------------------------------------------
 * PURPOSE:
 * Reads company data from the "ORM" sheet and splits it
 * into separate sheets based on the "Sector" column.
 *
 * HOW IT WORKS:
 * 1. Reads all rows from the "ORM" sheet.
 * 2. Groups data rows by sector (column H in the sheet).
 * 3. For each sector:
 *    - Creates a new sheet with the sector name (or updates it if it exists).
 *    - Writes the header row.
 *    - Writes all companies in that sector under it.
 *  4. Truncates sheet names to 100 characters max 
 *    (Google Sheets limit is 100).
 *
 * OUTPUT:
 * One sheet per sector containing only that sector's companies.
 *
 * DEPENDENCIES:
 * - The "ORM" sheet must exist.
 * - Sector column must be at index 7 (column H) zero-based.
 */

function splitCompaniesBySector() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();// Active spreadsheet
  const sourceSheet = ss.getSheetByName("ORM");// Master ORM data sheet

// Fail fast if "ORM" sheet is missing
  if (!sourceSheet) {
    throw new Error('Sheet "ORM" not found. Please check the sheet name.');
  }

  const data = sourceSheet.getDataRange().getValues();// All cells in ORM
  const header = data[0]; // First row: headers
  const rows = data.slice(1); // All data rows
  const sectorColIndex = 7; // Column H (0-based)

  const sectorGroups = {};// Object to store rows grouped by sector

    // --- Group rows by sector value ---
  for (const row of rows) {
    const sector = row[sectorColIndex];
    if (!sector) continue;// Skip rows without sector data

    const cleanSector = sector.toString().trim();
    if (!sectorGroups[cleanSector]) {
      sectorGroups[cleanSector] = [];
    }
    sectorGroups[cleanSector].push(row);
  }

// Get all current sheet names to check for existing sheets
  const existingSheets = ss.getSheets().map(s => s.getName());

  // Create or update sector sheets
  for (const sector in sectorGroups) {
    const safeSheetName = sector.substring(0, 99); // max 100 characters
    let sectorSheet = ss.getSheetByName(safeSheetName);

    if (!sectorSheet) {
      sectorSheet = ss.insertSheet(safeSheetName);// Create if doesn't exist
    } else {
      sectorSheet.clearContents();// Reset if it exists
    }

    // Set headers and sector data
    sectorSheet.getRange(1, 1, 1, header.length).setValues([header]);
    sectorSheet.getRange(2, 1, sectorGroups[sector].length, header.length).setValues(sectorGroups[sector]);
  }

  SpreadsheetApp.flush();
  Logger.log("Sector-wise sheets created/updated from sheet 'ORM'.");
}