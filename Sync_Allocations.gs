function syncAllocationsOptimized() {
   /**
   * This function synchronizes the allocation of companies to team members.
   * It compares the 'Company Allocation' (Column F) and 'Sync Tracker' (Column S) 
   * in each sheet of the source spreadsheet(sectorwise ed ug).
   * If there's a mismatch, it:
   * A:REALLOCATION:
   * 1. Removes the entry from the old member's sheet (in case of reallocation),
   * 2. Adds it to the new member's sheet,
   * 3. Updates the sync tracker.
   * B:DELETION:
   * 1.Deletes the company from old member's sheet and removes their name from sync tracker as well.
   * C:NEW ALLOCATION:
   * 1. adds company along with website,linkedin, sector to the subsheet 
   * 1.updates sync tracker column with respective team member's name
   * Sheets like 'Companies lost', 'Dump', 'Past Recruiters+Outreached', 'Mastersheet' are skipped from this process,to optimise process little.
   */
  
  const SOURCE_SPREADSHEET_ID = '1k9azj87D7UxV54-ChmElVC7fveXoOPALbHP2lRJLscQ'; //sectorwise EDUG
  const DESTINATION_SPREADSHEET_ID = '1HZghJCT6jmsJyHQG6KWFrNBYcba2QTQdJnoOU42E0UU'; //ED UG

  const EXCLUDED_SHEETS = ['Companies lost', 'Dump', 'Past Recruiters+Outreached', 'Mastersheet'];
  const ALLOCATION_COL = 5; // Column F - company allocation
  const SYNC_COL = 18; // Column S- sync tracker
  const DATA_COLS = [0, 1, 2, 7]; // A, B, C, H

  const sourceSpreadsheet = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
  const destSpreadsheet = SpreadsheetApp.openById(DESTINATION_SPREADSHEET_ID);
  const allSheets = sourceSpreadsheet.getSheets();

  allSheets.forEach(sheet => {
    const sheetName = sheet.getName();
    if (EXCLUDED_SHEETS.includes(sheetName)) return;

    const sourceData = sheet.getDataRange().getValues();
    const changes = [];

     // Step 1: Detect changes
    /**
     * Step 1: Check for rows where allocation (Column F) and sync (Column S) differ.
     * Save such mismatched rows for processing in the 'changes' list.
     */
   
    for (let i = 1; i < sourceData.length; i++) {
      const row = sourceData[i];
      const allocation = row[ALLOCATION_COL];
      const sync = row[SYNC_COL];

       // Skip rows where there's no change in allocation and Track change: store row index and new/old member names
      if (allocation === sync || (!allocation && !sync)) continue;        

      changes.push({
        rowIndex: i,
        oldMember: sync,
        newMember: allocation
      });
    }

    if (changes.length === 0) return; // Skip if no changes needed

    // Step 2: Apply changes
     /**
     * Step 2: For each changed row:
     * - Remove the row from the old member's sheet (if needed)
     * - Add the updated row to the new member's sheet
     * - Update sync tracker with the new member
     * * Get the  data for the row, but only read it after confirming mismatch sync tracker.
       * Extract A, B, C, and H columns from the row.
     */

    changes.forEach(change => {
      const rowIndex = change.rowIndex;
      const row = sheet.getRange(rowIndex + 1, 1, 1, Math.max(...DATA_COLS) + 1).getValues()[0];
      const rowData = [row[0], row[1], row[2], row[7]]; // A, B, C, H

      const oldMember = change.oldMember;
      const newMember = change.newMember;

      // Delete from old sheet if applicable
      if (oldMember) {
        const oldSheet = destSpreadsheet.getSheetByName(oldMember);
        if (oldSheet) {
          const oldData = oldSheet.getDataRange().getValues();
          for (let i = 1; i < oldData.length; i++) {
            if (
              oldData[i][0] === rowData[0] &&
              oldData[i][1] === rowData[1] &&
              oldData[i][2] === rowData[2]
            ) {
              oldSheet.deleteRow(i + 1);
              break;
            }
          }
        }
      }

      // Add to new sheet if applicable
      if (newMember) {
        const newSheet = destSpreadsheet.getSheetByName(newMember);
        if (newSheet) {
          newSheet.appendRow(rowData);
        }
      }

      // Update Sync Tracker (Column S)
      sheet.getRange(rowIndex + 1, SYNC_COL + 1).setValue(newMember || '');
    });
  });
}