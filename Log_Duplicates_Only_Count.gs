function logDuplicatesInAllTeamSheets() {
  const teamSheets = [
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

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  teamSheets.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const totalRows = sheet.getLastRow();
    if (totalRows < 2) return;

    const values = sheet.getRange(2, 1, totalRows - 1, 1).getValues(); // Column A
    const companyCount = {};

    values.forEach(row => {
      const company = row[0]?.toString().trim();
      if (!company) return;
      companyCount[company] = (companyCount[company] || 0) + 1;
    });

    const duplicates = Object.entries(companyCount)
      .filter(([_, count]) => count > 1)
      .map(([company, count]) => `🔁 ${company} → ${count} times`);

    if (duplicates.length > 0) {
      Logger.log(`📄 In ${sheetName} sheet:`);
      duplicates.forEach(line => Logger.log(line));
      Logger.log('');
    }
  });
}