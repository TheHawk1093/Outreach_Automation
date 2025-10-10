/**
 * updateCompaniesLostColumnWise()
 * ---------------------------------------------------------------------------
 * PURPOSE:
 * Reads a "Copy of Clashes Summary" sheet, detects companies marked in YELLOW 
 * (#ffff00) by team columns, and generates a "Companies lost" sheet where:
 *    - Each column represents a team
 *    - First row = team name (header)
 *    - Below = company names that team has lost
 * HOW IT WORKS:
 * 1. Opens:
 *    - Source sheet: "Copy of Clashes Summary"
 *    - Destination sheet: "Companies lost"
 * 2. Reads all values and background colors from source.
 * 3. Loops through each cell:
 *      - If background is yellow (#ffff00) AND company name exists:
 *          → Adds the company to that team's lost list.
 * 4. Clears "Companies lost" sheet.
 * 5. Writes results in column‑wise format:
 *      - Each team in its own column
 *      - Row 1 = team name
 *      - Row 2+ = lost companies
 */

function updateCompaniesLostColumnWise() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName("Copy of Clashes Summary");
  const lostSheet = ss.getSheetByName("Companies lost");
 // Validate both sheets exist
  if (!sourceSheet || !lostSheet) {
    Logger.log("Required sheets not found.");
    return;
  }
// Read values and background colors from source
  const values = sourceSheet.getDataRange().getValues();
  const backgrounds = sourceSheet.getDataRange().getBackgrounds();
  const headerRow = values[0]; // First row: team names
  const teamCompanyMap = {};// { teamName: [company1, company2, ...] }

  // --- Identify lost companies marked in yellow ---
  for (let row = 1; row < values.length; row++) {// Skip header row
    for (let col = 0; col < values[0].length; col++) {
      const color = backgrounds[row][col].toLowerCase();// Cell background color
      const company = values[row][col];// Company name
      const team = headerRow[col];// Team from header row
      // If cell is yellow and has a company name, add to team list
      if (color === "#ffff00" && company) {
        if (!teamCompanyMap[team]) {
          teamCompanyMap[team] = [];
        }
        teamCompanyMap[team].push(company);
      }
    }
  }

 // Clear previous "Companies lost" data
  lostSheet.clearContents();

  const teams = Object.keys(teamCompanyMap);
  const numCols = teams.length;
  const maxRows = Math.max(...teams.map(t => teamCompanyMap[t].length)) + 1;

  // Prepare output array with uniform length rows
  const output = [];

  for (let row = 0; row < maxRows; row++) {
    // --- Prepare output array ---
    const outputRow = [];
    for (let col = 0; col < numCols; col++) {
      const team = teams[col];
      if (row === 0) {
        outputRow.push(team); // Header
      } else {
        outputRow.push(teamCompanyMap[team][row - 1] || ""); // Company or empty
      }
    }
    output.push(outputRow);
  }

   // Write to "Companies lost" sheet
  lostSheet.getRange(1, 1, output.length, output[0].length).setValues(output);
  Logger.log("Column-wise lost companies written successfully.");
}