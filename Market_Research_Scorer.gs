/**
 * rankCompaniesInAllValidSectorSheets()
 * ------------------------------------------------
 * PURPOSE:
 * Ranks companies within each sector sheet based on
 * multiple performance factors and writes the rank
 * back to the sheet.
 * * HOW IT WORKS:
 * 1. Loops through a predefined list of "valid sector" sheets.
 * 2. For each sheet:
 *    - Reads company data.
 *    - Extracts metrics:
 *         CTC (salary), number of employees,
 *         IITians in workforce, offices in India,
 *         offices internationally.
 *    - Normalizes metrics relative to the max
 *      in that sheet for fair comparison.*    - Calculates an overall weighted score:
 *         CTC = 40%
 *         Employees = 25%
 *         Offices in India = 25%
 *         IITians = 10%
 *         Intl office bonus = +5% if applicable
 *    - Sorts companies by score (highest first).
 *    - Inserts a "Rank" column as the first column.
 * 3. Clears old sheet contents and writes ranked results
 *    with updated headers.
 */
 function rankCompaniesInAllValidSectorSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();// Active spreadsheet

// List of sector sheets to process
  const validSectors = [
    "Automotive", "Biomedical", "Robotics", "Mechatronics",
    "Computer Vision/AI-ML", "Product Design", "CAD/CAM",
    "Manufacturing", "Wearables", "Surgical Instruments and Assistive Technology",
    "PM/Consult", "SDE", "Finance", "Aerospace", "Defense",
    "Consumer Goods", "Research", "semiconductor", "automation"
  ];
// Process each sector sheet
  for (const sector of validSectors) {
    const sheet = ss.getSheetByName(sector);
    if (!sheet) continue;// Skip if missing


    const data = sheet.getDataRange().getValues();
    if (data.length < 2) continue;// Skip if no data rows
    const header = data[0];// First row = column names
    const rows = data.slice(1);// Remaining rows = val

    const CTC_COL = 10;         // Column K
    const EMP_COL = 11;         // Column L
    const IIT_COL = 14;         // Column O
    const OFFICES_INDIA_COL = 15;  // Column P
    const OFFICES_INT_COL = 16;    // Column Q
    
// Extract and parse relevant metrics
    const parsedRows = rows.map(row => {
      const ctc = parseFloat((row[CTC_COL] + "").match(/\d+(\.\d+)?/)) || 0;
      const emp = parseInt((row[EMP_COL] + "").replace(/\D/g, "")) || 0;
      const iit = (row[IIT_COL] + "").toLowerCase().trim() === "yes" ? 1 : 0;
      const officesIndia = parseInt((row[OFFICES_INDIA_COL] + "").replace(/\D/g, "")) || 0;
      const officesIntl = parseInt((row[OFFICES_INT_COL] + "").replace(/\D/g, "")) || 0;
      const intlBonus = officesIntl > 0 ? 0.05 : 0;// Bonus for international presence

      return { row, ctc, emp, iit, officesIndia, intlBonus };
    });
 // Maximum values in the current sheet (for normalization)
    const maxCTC = Math.max(...parsedRows.map(r => r.ctc)) || 1;
    const maxEmp = Math.max(...parsedRows.map(r => r.emp)) || 1;
    const maxOfficesIndia = Math.max(...parsedRows.map(r => r.officesIndia)) || 1;

    // Scoring: CTC (40%), Employees (25%), Offices in India (25%), IITians (10%), Intl Bonus (5%)
    // Calculate weighted score for each company
    parsedRows.forEach(obj => {
      const ctcScore = obj.ctc / maxCTC;
      const empScore = obj.emp / maxEmp;
      const officeScore = obj.officesIndia / maxOfficesIndia;
      const iitScore = obj.iit ? 1 : 0;

      obj.score =
        (ctcScore * 0.4) +
        (empScore * 0.25) +
        (officeScore * 0.25) +
        (iitScore * 0.1) +
        obj.intlBonus;
    });

    // Sort by descending score
    parsedRows.sort((a, b) => b.score - a.score);

    // Add rank and reconstruct rows
    const rankedData = parsedRows.map((obj, index) => [index + 1, ...obj.row]);
    const newHeader = ["Rank", ...header];

    sheet.clearContents();
    sheet.getRange(1, 1, 1, newHeader.length).setValues([newHeader]);
    sheet.getRange(2, 1, rankedData.length, newHeader.length).setValues(rankedData);
  }

  SpreadsheetApp.flush();
  Logger.log("Ranking complete for all valid sector sheets.");
}