/**
 * Goes through "Teamwise Companies". For each team, add to its header the count of its companies that clash with others (based on the "Clashes / Comments" column)
 */

function countClashes(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);

  sheet.getRange('A1:1').getMergedRanges().forEach(
    teamcell => {
      if (teamcell.getNumColumns() != 5) {
        console.log(`${teamcell.getA1Notation()} does not have 5 columns in name`);
        return;
      }

      var clashcol = teamcell.getColumn() + 3; // 3rd column must be the "Clashes / Comments" column
      if (sheet.getRange(2, clashcol).getValue() != 'Clashes / Comments') {
        console.log(`${clashcol} is not the clashcolumn for ${teamcell.getValue()}. Found: ${sheet.getRange(2, clashcol).getValue()}`);
        return;
      }

      var lastRow = sheet.getLastRow();
      teamcell.setValue(teamcell.getValue() + ' (' + sheet.getRange(3, clashcol, lastRow).getValues().filter(s => s != '').length + ')');
    }
  );
}

function runCountClashes() {
  countClashes('Teamwise Companies');
}