/**
 * For every verdict in the "Verdicts" sheet, write the verdict in "Teamwise Companies"
 * at every instance of the company in "Teamwise Companies" (mainSheet)
 */

function updateVerdicts(mainSheetName, verdictSheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var mainSheet = ss.getSheetByName(mainSheetName);
  var verdictSheet = ss.getSheetByName(verdictSheetName);

  // Working: for each company in verdictSheet - search for company website in mainSheet
  // for all occurances, if the previous two columns (in that row) have same values as in verdictSheet, then store required update
  // write to sheet at end

  var updates = new Map();

  var lastRow = verdictSheet.getLastRow();
  verdictSheet.getRange(2, 1, lastRow, 4).getValues()
    .forEach(
      company => {
        if (company[2] == '' || company[2] == null) {
          return;
        }

        mainSheet.createTextFinder(company[2]).findAll().forEach(r => {
          var row_num = r.getRow(); var col_num = r.getColumn();

          /* if (col_num < 3) {
            // console.log(`${col_num} is less than 3`);
          } else if (mainSheet.getRange(row_num, col_num - 2).getValue() != company[0]) {
            // console.log(`Name: ${mainSheet.getRange(row_num, col_num - 2).getValue()} does not match company name ${company[0]}`);
          } else if (mainSheet.getRange(row_num, col_num - 1).getValue() != company[1]) {
            // console.log(`Linkedin ${mainSheet.getRange(row_num, col_num - 1).getValue()} doesn\'t match for ${company[1]}`);
          } else { */

          if (col_num < 3) {
            return;
          } 
          
          var otherfields = mainSheet.getRange(row_num, col_num - 2, 1, 2).getValues()[0];
          if (otherfields[0] == company[0] && otherfields[1] == company[1]) {
            updates.set([row_num, col_num + 2], company[3]);
          }

        });
      }
    );

    updates.forEach(
      (verdict, loc) => {
        mainSheet.getRange(loc[0], loc[1]).setValue(verdict);
      }
    );

  // Notes:
  // Should we implement binary search??
  // Currently all 3 fields strictly match. Should only websites match? Or put console.log for approximate matches?
}

function runUpdateVerdict() {
  updateVerdicts('Teamwise Companies', 'Verdicts');
}