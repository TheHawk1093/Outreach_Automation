/**
 * Google Apps Script to sync company allocations from a main spreadsheet 
 * (with sector-wise sheets) to a destination spreadsheet where each team 
 * member has their own sheet.
 *
 * Key Features:
 * - Tracks allocations using a "Sync Tracker" column.
 * - Detects new, changed, or removed team member allocations.
 * - Adds company data to the correct member sheet in the destination file.
 * - Deletes outdated rows from old sheets to prevent duplication.
 */

const DESTINATION_SPREADSHEET_ID = '1WMd8wAVcJIQceOzDIWY7_i0uMR2uLCb2y0qh0MFjo9M';
const ALLOCATION_COL = 5; // Column F (0-indexed)
const SYNC_TRACK_COL = 18; // Column S (0-indexed)
const EXCLUDED_SHEETS = ['Companies lost', 'Dump', 'Past Recruiters+Outreached'];

function syncCompanyAllocationsComplete() {
  const sourceSS = SpreadsheetApp.getActiveSpreadsheet();
  const destSS = SpreadsheetApp.openById(DESTINATION_SPREADSHEET_ID);

  const sectorSheets = sourceSS.getSheets().filter(sheet =>
    !EXCLUDED_SHEETS.includes(sheet.getName())
  );

  sectorSheets.forEach(sheet => {
    const dataRange = sheet.getDataRange();
    const data = dataRange.getValues();
    const numCols = data[0].length;

    // Ensure Sync Tracker Column exists
    if (numCols <= SYNC_TRACK_COL) {
      const missingCols = SYNC_TRACK_COL - numCols + 1;
      sheet.insertColumnsAfter(numCols, missingCols);
      sheet.getRange(1, SYNC_TRACK_COL + 1).setValue('Sync Tracker');
    }

    const rowsToSync = [];

    // First pass: collect all rows that need syncing
    for (let row = 1; row < data.length; row++) {
      const currentTM = data[row][ALLOCATION_COL];
      const lastSyncedTM = data[row][SYNC_TRACK_COL];

      if (!currentTM && !lastSyncedTM) continue; // nothing to sync

      if (currentTM === lastSyncedTM) continue; // already synced, skip

      const rowData = data[row].slice(0, 3);
      rowsToSync.push({
        rowIndex: row + 1,
        rowData,
        currentTM,
        lastSyncedTM
      });
    }

    // Second pass: process only rows that need syncing
    rowsToSync.forEach(({ rowIndex, rowData, currentTM, lastSyncedTM }) => {
      // Remove from old member sheet if applicable
      if (lastSyncedTM && lastSyncedTM !== currentTM) {
        deleteRowInMemberSheet(destSS, lastSyncedTM, rowData);
      }

      // If allocation is removed
      if (!currentTM && lastSyncedTM) {
        deleteRowInMemberSheet(destSS, lastSyncedTM, rowData);
        sheet.getRange(rowIndex, SYNC_TRACK_COL + 1).setValue('');
        return;
      }

      // Add to new member sheet
      if (currentTM) {
        const memberSheet = destSS.getSheetByName(currentTM);
        if (memberSheet) {
          memberSheet.appendRow(rowData);
          sheet.getRange(rowIndex, SYNC_TRACK_COL + 1).setValue(currentTM);
        } else {
          Logger.log(`No sheet found for team member: ${currentTM}`);
        }
      }
    });
  });

  SpreadsheetApp.flush();
}

function deleteRowInMemberSheet(destSS, teamMember, rowData) {
  const sheet = destSS.getSheetByName(teamMember);
  if (!sheet) return;

  const values = sheet.getDataRange().getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (
      row[0] === rowData[0] &&
      row[1] === rowData[1] &&
      row[2] === rowData[2]
    ) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
}