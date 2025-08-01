/**
 * Generates a summary sheet ("Clashes Summary") listing departments with clashes,
 * the number of companies involved in each, and the company names.
 * Reads data from the "ORM" sheet, processes department clashes,
 * and outputs a formatted summary sheet.
 */
function generateClashSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("ORM");  // Main sheet with data
  const data = sheet.getDataRange().getValues();

  const clashMap = {};

  for (let i = 1; i < data.length; i++) {
    const companyName = data[i][0];
    const clashes = data[i][3];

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

  const headerRange = summarySheet.getRange(1, 1, 1, lastCol);
  headerRange.setFontWeight("bold").setBackground("#d9e1f2").setFontSize(11).setHorizontalAlignment("center");

  const countRange = summarySheet.getRange(2, 1, 1, lastCol);
  countRange.setFontWeight("bold").setFontColor("green").setHorizontalAlignment("center");

  summarySheet.getRange(1, 1, maxRows, lastCol).setBorder(true, true, true, true, true, true);
  summarySheet.autoResizeColumns(1, lastCol);
  summarySheet.setFrozenRows(2);  // Freeze header and count rows

  SpreadsheetApp.flush();
}