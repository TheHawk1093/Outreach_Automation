function fillSectorsForAllowedSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ormSheet = ss.getSheetByName('ORM');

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

  const ormData = ormSheet.getDataRange().getValues();
  const ormMap = {};

  // Build lowercase company -> sector map from ORM
  ormData.forEach(row => {
    const company = row[0]?.toString().trim().toLowerCase();  // Column A (company name)
    const sector = row[7]?.toString().trim();                 // Column H (sector)
    if (company && sector) {
      ormMap[company] = sector;
    }
  });

  allowedSheets.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const companyNames = sheet.getRange(2, 1, lastRow - 1).getValues(); // Column A
    const currentSectors = sheet.getRange(2, 4, lastRow - 1).getValues(); // Column D

    const updatedSectors = [];

    for (let i = 0; i < companyNames.length; i++) {
      const companyRaw = companyNames[i][0];
      const currentSector = currentSectors[i][0]?.toString().trim();

      if (!companyRaw || currentSector) {
        updatedSectors.push([currentSector]); // Skip if no company or already has sector
        continue;
      }

      const company = companyRaw.toString().trim().toLowerCase();

      if (ormMap[company]) {
        updatedSectors.push([ormMap[company]]);
      } else {
        updatedSectors.push(['']); // Leave blank if not found
      }
    }

    sheet.getRange(2, 4, updatedSectors.length, 1).setValues(updatedSectors);
    Logger.log(`✅ Sectors updated in ${sheetName}`);
  });
}