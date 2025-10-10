function collectRowsWithMissingContactInfo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const contactSheet = ss.getSheetByName("Contacts need to be extracted");

  const teamSheets = [
    'DPC Medha', 'DPC Ramya', 'DPC Yash', 'DPC Supriya',
    'DPC Dhanush', 'DPC Vidyashankar', 'PC Anish', 'PC Anup', 'PC Sanjay'
  ];

  const outputHeaders = [
    "PoC Name", "Company Name", "Company LinkedIn ID", "Company Website", "Sector",
    "HR Name", "Position", "HR LinkedIn ID", "HR Email ID", "HR Contact Number",
    "HR Alternate Email ID", "HR Alternate Contact Number"
  ];

  const output = [];

  for (const sheetName of teamSheets) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;

    const data = sheet.getDataRange().getValues();
    const richTextData = sheet.getDataRange().getRichTextValues();
    const header = data[0];

    const companyNameIndex = header.indexOf("Company Name");
    const companyLinkedInIndex = header.indexOf("Company LinkedIn ID");
    const companyWebsiteIndex = header.indexOf("Company Website");
    const sectorIndex = header.indexOf("Sector");

    const hrNameIndex = header.indexOf("HR Name");
    const positionIndex = header.indexOf("Position");
    const hrLinkedInIndex = header.indexOf("HR LinkedIn ID");
    const hrEmailIndex = header.indexOf("HR Email ID");
    const hrContactIndex = header.indexOf("HR Contact Number");
    const hrAltEmailIndex = header.indexOf("HR Alternate Email ID");
    const hrAltContactIndex = header.indexOf("HR Alternate Contact Number");

    let lastValidCompanyName = "";
    let lastValidSector = "";

    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const richRow = richTextData[r];

      // Backfill Company Name
      let companyName = row[companyNameIndex];
      if (companyName) {
        lastValidCompanyName = companyName;
      } else {
        companyName = lastValidCompanyName;
      }

      // Backfill Sector
      let sector = row[sectorIndex];
      if (sector) {
        lastValidSector = sector;
      } else {
        sector = lastValidSector;
      }

      const hrLinkedInRich = richRow[hrLinkedInIndex];
      const hrLinkedInURL = hrLinkedInRich.getLinkUrl();

      if (!hrLinkedInURL) continue;

      const hrEmail = row[hrEmailIndex];
      const hrContact = row[hrContactIndex];

      // Skip if both HR Email ID and HR Contact Number are empty
      if (!hrEmail && !hrContact) {
        const outputRow = [
          sheetName,
          companyName,
          row[companyLinkedInIndex],
          row[companyWebsiteIndex],
          sector,
          row[hrNameIndex],
          row[positionIndex],
          hrLinkedInURL,
          hrEmail,
          hrContact,
          row[hrAltEmailIndex],
          row[hrAltContactIndex]
        ];
        output.push(outputRow);
      }
    }
  }

  // Write to "Contacts need to be extracted"
  if (output.length > 0) {
    contactSheet.getRange(contactSheet.getLastRow() + 1, 1, output.length, outputHeaders.length).setValues(output);
  }
}