/**
 * generateClashSummary()
 * ------------------------------------------------
 * PURPOSE:
 * Creates a "Clashes Summary" sheet from the "ORM" sheet,
 * summarizing which departments have company clashes and
 * listing the companies involved.
 * 
 * HOW IT WORKS:
 * 1. Reads company clash data from the "ORM" sheet.
 * 2. For each row, splits the "clashes" column (index 3) into
 *    departments and maps department → list of companies.
 * 3. Creates (or replaces) a "Clashes Summary" sheet.* 4. Writes:
 *      - Row 1: Department names
 *      - Row 2: Clash counts per department
 *      - Row 3+: Company names that clash in that department
 * 5. Formats the summary sheet for readability:
 *      - Bolds headers and counts
 *      - Colors header row
 *      - Freezes first 2 rows
 *      - Sets borders and auto‑resizes columns
 *
 * OUTPUT:
 * A pivot‑style summary showing clashes per department and
 * the list of companies for each. * DEPENDENCIES:
 * - "ORM" sheet with:
 *      Col 0 → Company Name
 *      Col 3 → Clashes (comma‑separated department names)
 */

function generateClashSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("ORM");  // Main sheet with data
  const data = sheet.getDataRange().getValues();// All data rows & columns

  const clashMap = {};// dept → array of company names
// --- Build clash map from ORM data ---
  for (let i = 1; i < data.length; i++) {// start at 1 to skip header
    const companyName = data[i][0]; // Column A: Company Name
    const clashes = data[i][3];// Column D: Clashes list

    if (clashes) {
      const departments = clashes.split(",").map(dep => dep.trim());

      departments.forEach(dep => {
        if (!clashMap[dep]) clashMap[dep] = [];
        clashMap[dep].push(companyName);
      });
    }
  }

  // Remove old summary sheet if exists
  const oldSheet = ss.getSheetByName("Clashes Summary");
  if (oldSheet) ss.deleteSheet(oldSheet);

  const summarySheet = ss.insertSheet("Clashes Summary");
  const departments = Object.keys(clashMap);

  // Write headers and data
  departments.forEach((dep, colIndex) => {
    summarySheet.getRange(1, colIndex + 1).setValue(dep);                        // Department header
    summarySheet.getRange(2, colIndex + 1).setValue(clashMap[dep].length);      // Count
    clashMap[dep].forEach((company, rowIndex) => {
      summarySheet.getRange(rowIndex + 3, colIndex + 1).setValue(company);      // Company names
    });
  });

  // Formatting: bold headers, center align counts, auto resize
  const lastCol = departments.length;
  const maxRows = Math.max(...Object.values(clashMap).map(arr => arr.length)) + 2;

  // Style header row
  const headerRange = summarySheet.getRange(1, 1, 1, lastCol);
  headerRange.setFontWeight("bold").setBackground("#d9e1f2").setFontSize(11).setHorizontalAlignment("center");

  // Style count row
  const countRange = summarySheet.getRange(2, 1, 1, lastCol);
  countRange.setFontWeight("bold").setFontColor("green").setHorizontalAlignment("center");
  
  // Borders for all filled cells
  summarySheet.getRange(1, 1, maxRows, lastCol).setBorder(true, true, true, true, true, true);
  summarySheet.autoResizeColumns(1, lastCol);
  summarySheet.setFrozenRows(2);  // Freeze header and count rows

  SpreadsheetApp.flush();
}