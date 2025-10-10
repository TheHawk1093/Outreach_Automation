/**
 * In the "Clashes" sheet, for each name marked in yellow, delete every instance of the company from all other teams' columns.
 * Also, append this company to the corresponding team's column in "Companies Lost". 
 */

function deleteClashes(clashSheetName, lostSheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var clashSheet = ss.getSheetByName(clashSheetName);

  var clashRange = clashSheet.getDataRange();

  var colors = clashRange.getBackgrounds();
  var companies = clashRange.getValues();

  // Collect companies to be updated
  var yellowcompanies = [];
  var lostcompanies = new Map()

  for (const [rowno, row] of colors.entries()) {
    for (const [colno, cell] of row.entries()) {
      if (cell == '#ffff00') {
        var cname = companies[rowno][colno], teamname = companies[0][colno];
        yellowcompanies.push([cname, rowno, colno]);

        var prev = lostcompanies.get(teamname) || [];
        prev.push(cname);
        lostcompanies.set(teamname, prev);
      }
    }
  }

  // Chage the value in companies array
  for (const [rowno, row] of companies.entries()) {
    for (const [colno, cell] of row.entries()) {
      for (const c of yellowcompanies) {
        if (c[0] == cell && (c[1] != rowno || c[2] != colno)) {
          companies[rowno][colno] = '';
        }
      }
    }
  }
  clashRange.setValues(companies);

  // Update lost sheet
  var lostSheet = ss.getSheetByName(lostSheetName);
  var lostData = lostSheet.getRange(1, 1, lostSheet.getMaxRows(), lostSheet.getMaxColumns()).getValues();

  // Updating existing columns
  var colno = 0;
  for (const team of lostData[0]) {
    if (lostcompanies.has(team)) {
      var teamlist = lostcompanies.get(team);
      lostcompanies.delete(team);

      for (let rowno = 1, rmax = lostData.length; rowno < rmax && teamlist.length > 0; rowno++) {
        if (lostData[rowno][colno] == '') {
          lostData[rowno][colno] = teamlist.pop();
        } else {
          var x = teamlist.indexOf(lostData[rowno][colno]);
          if (x > -1)
            teamlist.splice(x, 1);
        }
      }
    }

    if (team != '')
      colno++;
  }

  // Updating non-existing companies
  for (const [team, teamlist] of lostcompanies) {
    lostData[0][colno] = team;
    // All cells empty, can update all
    for (let rowno = 1, rmax = lostData.length; rowno < rmax && teamlist.length > 0; rowno++) {
      lostData[rowno][colno] = teamlist.pop();
    }

    colno++;
  }

  lostSheet.getRange(1, 1, lostSheet.getMaxRows(), lostSheet.getMaxColumns()).setValues(lostData);
}

function runDeleteClashes() {
  deleteClashes('Clashes', 'Companies Lost');
}