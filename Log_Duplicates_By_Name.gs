/**
 * logDuplicateCompaniesByNameOnly()
 * ---------------------------------------------------------------------------
 * PURPOSE:
 * Checks a list of recruiting/placement sheet tabs to find companies (by name, col A)
 * that appear in more than one sheet, logging duplicates with counts and sheet names.
 * 
 * HOW IT WORKS:
 * - For each allowed sheet:
 *   - Reads company names from column A (row 2 onward; assumes row 1 is header)
 *   - Tracks where each company appears and how many times
 * - At the end, logs any company present in two or more sheets, listing all sheets
 *   and showing the total count across sheets.
 *
 * OUTPUT:
 * - Results shown in Apps Script logs:
 *      <Company name> → <total count> times in: <sheet list>
 */
function logDuplicateCompaniesByNameOnly() {
  const destSS = SpreadsheetApp.openById('1DOkeNKpz6k71bZofGJOdo-j62ZebqWzgHRx2D5BGOvg'); // Destination Spreadsheet
  const allowedSheets = [
    'DPC Medha',
    'DPC Ramya',
    'DPC Yash',
    'DPC Supriya',
    'DPC Dhanush',
    'DPC Vidyashankar',
    'PC Anish',
    'PC Anup',
    'PC Sanjay'
  ];

  const companyMap = {}; // { companyName: { count, sheets } }

  allowedSheets.forEach(sheetName => {
    const sheet = destSS.getSheetByName(sheetName);
    if (!sheet) return;

    const totalRows = sheet.getLastRow();
    if (totalRows < 2) return; // skip empty or header-only sheets

    const values = sheet.getRange(2, 1, totalRows - 1, 1).getValues(); // Column A from row 2 onward

    for (let i = 0; i < values.length; i++) {
      const company = values[i][0]?.toString().trim();
      if (!company) continue;
// Record company, increment count, record sheet where found
      if (!companyMap[company]) {
        companyMap[company] = { count: 0, sheets: new Set() };
      }

      companyMap[company].count++;
      companyMap[company].sheets.add(sheetName);
    }
  });
// Log duplicates: appearing on more than one sheet
  Logger.log("🔍 Duplicate Companies (by Column A only, excluding headers):");
  for (const company in companyMap) {
    const entry = companyMap[company];
    if (entry.sheets.size > 1) {
      Logger.log(`🔁 ${company} → ${entry.count} times in: ${Array.from(entry.sheets).join(', ')}`);
    }
  }
}