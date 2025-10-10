// == Master Sheet Sync & Color Script == //
// This script helps manage and color rows based on 'Final Verdict', 'Clashes', and 'Companies Lost'.
// It also syncs rows with company allocations to a master sheet.

/** --------------------------------------------------------------------------
 * FUNCTION OVERVIEW
 * --------------------------------------------------------------------------
 * 1. onEdit(e)
 *    - Fires when any sheet cell is edited.
 *    - If the edit is in "companies lost" → re‑colors all sheets.
 *    - If the edit is in Final Verdict, Clashes, or Company column → color that row.
 *
 * 2. findCompanyAllocationColumn(sheet)
 *    - Returns the column number of "Company Allocation" (or "Allocation") in a sheet,
 *      or `null` if not found.
 *
 * 3. copyRowToMastersheet(sourceSheet, rowNumber, sourceSheetName)
 *    - Copies the first 9 cells from a given row, plus the source sheet name,
 *      into "mastersheet".
 *    - Creates "mastersheet" if it doesn’t exist (with headers).
 *    - Avoids duplicate entries based on first 9 cells.
 *
 * 4. processAllExistingAllocations()
 *    - Loops through all sheets (except mastersheet) and copies any rows
 *      that have a "Company Allocation" value into mastersheet.
 *    - Displays a summary alert.
 *
 * 5. rebuildMastersheet()
 *    - Deletes mastersheet if it exists, then rebuilds it from scratch
 *      using processAllExistingAllocations().
 *
 * DEPENDENCIES:
 * - colorSingleRowWithCompanyCheck(), findColumnByHeader(), findCompanyColumn(),
 *   forceColorAllExistingData(), getCompaniesLost() — assumed to be defined elsewhere.
 * - Google Sheets container‑bound script triggers enabled for onEdit().
 *
 * ============================================================================
 */

// Enhanced onEdit function with correct priority
function onEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const row = range.getRow();
  const column = range.getColumn();
  
  // Skip header row
  if (row === 1) return;
  
  // If edit was in "companies lost" sheet, refresh all sheets
  if (sheet.getName().toLowerCase() === 'companies lost') {
    console.log('Companies lost sheet was edited, refreshing all sheets...');
    forceColorAllExistingData();
    return;
  }
  
  // Find the column numbers for this sheet
  const finalVerdictCol = findColumnByHeader(sheet, 'final verdict');
  const clashesCol = findColumnByHeader(sheet, 'clashes');
  const companyCol = findCompanyColumn(sheet);
  
  // Skip if no required columns
  if (!finalVerdictCol || !clashesCol) return;
  
  // Update if edit was in Final Verdict, Clashes, or Company columns
  if (column === finalVerdictCol || column === clashesCol || column === companyCol) {
    colorSingleRowWithCompanyCheck(sheet, row);
  }
}

/*copying company to mastersheet if company is alloted*/
// Function to find company allocation column
function findCompanyAllocationColumn(sheet) {
  const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  for (let i = 0; i < headerRow.length; i++) {
    const cellValue = headerRow[i].toString().toLowerCase().trim();
    if (cellValue.includes('company allocation') || cellValue.includes('allocation')) {
      return i + 1; // Return column number (1-based)
    }
  }
  
  return null; // Column not found
}

// Function to copy a single row to mastersheet
function copyRowToMastersheet(sourceSheet, rowNumber, sourceSheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Get or create mastersheet
  let masterSheet = ss.getSheetByName('mastersheet');
  if (!masterSheet) {
    masterSheet = ss.insertSheet('mastersheet');
    
    // Add headers to mastersheet from first source sheet
    const sourceHeaders = sourceSheet.getRange(1, 1, 1, 9).getValues()[0];
    const headersWithSource = sourceHeaders.concat(['Source Sheet']); // Add source sheet column
    masterSheet.getRange(1, 1, 1, headersWithSource.length).setValues([headersWithSource]);
  }
  
  // Get first 9 cells from the row
  const rowData = sourceSheet.getRange(rowNumber, 1, 1, 9).getValues()[0];
  
  // Add source sheet name as additional column
  const rowDataWithSource = rowData.concat([sourceSheetName]);
  
  // Check if this row already exists in mastersheet (avoid duplicates)
  const existingData = masterSheet.getDataRange().getValues();
  const isDuplicate = existingData.some(function(existingRow, index) {
    if (index === 0) return false; // Skip header row
    return JSON.stringify(existingRow.slice(0, 9)) === JSON.stringify(rowData);
  });
  
  if (!isDuplicate) {
    // Find the first empty row in masterSheet
    const masterLastRow = masterSheet.getLastRow();
    const pasteRow = masterLastRow + 1;
    
    // Paste the data
    masterSheet.getRange(pasteRow, 1, 1, rowDataWithSource.length).setValues([rowDataWithSource]);
    
    console.log(`Copied row ${rowNumber} from sheet "${sourceSheetName}" to mastersheet row ${pasteRow}`);
    return true;
  } else {
    console.log(`Row ${rowNumber} from sheet "${sourceSheetName}" already exists in mastersheet`);
    return false;
  }
}

// Function to process all existing company allocation data
function processAllExistingAllocations() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  let totalProcessed = 0;
  let totalCopied = 0;
  
  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    
    // Skip mastersheet itself
    if (sheetName.toLowerCase() === 'mastersheet') {
      return;
    }
    
    // Find company allocation column
    const allocationCol = findCompanyAllocationColumn(sheet);
    
    if (allocationCol) {
      const lastRow = sheet.getLastRow();
      console.log(`Processing sheet: ${sheetName}, Allocation column: ${allocationCol}, Last row: ${lastRow}`);
      
      // Process each row starting from row 2 (skip header)
      for (let i = 2; i <= lastRow; i++) {
        const allocationValue = sheet.getRange(i, allocationCol).getValue();
        
        // If allocation column has a value (not empty)
        if (allocationValue !== '' && allocationValue !== null && allocationValue !== undefined) {
          const wasCopied = copyRowToMastersheet(sheet, i, sheetName);
          totalProcessed++;
          if (wasCopied) totalCopied++;
        }
      }
    } else {
      console.log(`Sheet "${sheetName}" does not have company allocation column`);
    }
  });
  
  SpreadsheetApp.getUi().alert(`Processing complete!\nTotal rows processed: ${totalProcessed}\nNew rows copied: ${totalCopied}`);
}

// Function to clear mastersheet and rebuild from scratch
function rebuildMastersheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Delete existing mastersheet if it exists
  const existingMastersheet = ss.getSheetByName('mastersheet');
  if (existingMastersheet) {
    ss.deleteSheet(existingMastersheet);
  }
  
  // Process all existing allocations (will create new mastersheet)
  processAllExistingAllocations();
}

// Unified onEdit handler (for coloring + syncing)

function onEdit(e) {
  try {
    const sheet = e.range.getSheet();
    const editedCell = e.range;
    const row = editedCell.getRow();
    const col = editedCell.getColumn();
    
    // Ignore header row
    if (row === 1) return;
    
    // Skip if editing mastersheet
    if (sheet.getName().toLowerCase() === 'mastersheet') return;
    
    // Find company allocation column
    const allocationCol = findCompanyAllocationColumn(sheet);
    
    if (allocationCol === null) {
      // This sheet does not have company allocation column
      return;
    }
    
    if (col !== allocationCol) {
      // Edited column is not company allocation column
      return;
    }
    
    const val = editedCell.getValue();
    if (val === '' || val === null) {
      // Blank or no selection, so do nothing
      return;
    }
    
    // Copy this row to mastersheet
    copyRowToMastersheet(sheet, row, sheet.getName());
    
  } catch (error) {
    console.error('Error in onEdit function:', error);
  }
}

// Function to check which sheets have company allocation column
function debugCompanyAllocationSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  console.log('=== Company Allocation Column Detection ===');
  
  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    const allocationCol = findCompanyAllocationColumn(sheet);
    
    if (allocationCol) {
      const lastRow = sheet.getLastRow();
      let filledCount = 0;
      
      // Count how many rows have allocation values
      for (let i = 2; i <= lastRow; i++) {
        const value = sheet.getRange(i, allocationCol).getValue();
        if (value !== '' && value !== null && value !== undefined) {
          filledCount++;
        }
      }
      
      console.log(`✓ Sheet: ${sheetName} - Column: ${allocationCol} - Filled rows: ${filledCount}`);
    } else {
      console.log(`✗ Sheet: ${sheetName} - No company allocation column found`);
    }
  });
}

// Function to manually copy a specific row
function copySpecificRow(sheetName, rowNumber) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${sheetName}" not found`);
    return;
  }
  
  const allocationCol = findCompanyAllocationColumn(sheet);
  if (!allocationCol) {
    SpreadsheetApp.getUi().alert(`Sheet "${sheetName}" does not have company allocation column`);
    return;
  }
  
  const allocationValue = sheet.getRange(rowNumber, allocationCol).getValue();
  if (allocationValue === '' || allocationValue === null) {
    SpreadsheetApp.getUi().alert(`Row ${rowNumber} in sheet "${sheetName}" has no allocation value`);
    return;
  }
  
  const wasCopied = copyRowToMastersheet(sheet, rowNumber, sheetName);
  if (wasCopied) {
    SpreadsheetApp.getUi().alert(`Row ${rowNumber} from "${sheetName}" copied to mastersheet`);
  } else {
    SpreadsheetApp.getUi().alert(`Row ${rowNumber} from "${sheetName}" already exists in mastersheet`);
  }
}

 /** Helper Functions:
 * 
 * 1. **Conditional Row Coloring**  
 *     - On every edit, it colors rows based on:
 *        RED    → Final Verdict filled (highest priority)  
 *        ORANGE → Company appears in "companies lost" sheet  
 *        YELLOW → Clashes filled  
 *     - If "companies lost" sheet is modified, it re‑colors all sheets.
 *
 *  2. **Company Allocation Tracking**  
 *     - If a row in any sheet has a value in the "Company Allocation" column,
 *       it is copied into a central "mastersheet".
 *     - Supports bulk rebuild of mastersheet from all sheets.
 * 
 * 3. forceColorAllExistingData()
 *    - Loops through all sheets (excluding "companies lost").
 *    - Clears prior background colors.
 *    - Applies conditional coloring rules to all rows with data.
 *
 * 4. colorSingleRowWithCompanyCheck(sheet, row)
 *    - Same coloring rules as above but applies to one specific row.
 *    - Used when updating just one record instead of entire sheet.
 *
 * 5. getCompaniesLost()
 *    - Reads the "companies lost" sheet’s first column.
 *    - Returns a lowercase array of company names for coloring checks.
 *
 * 6. findCompanyColumn(sheet)
 *    - Searches the header row of a sheet to find a column containing
 *      "company", "client", or "organization" (case‑insensitive).
 *
 * 7. findColumnByHeader(sheet, headerName)
 *    - Finds a column number by matching against specific strings:
 *        - "final verdict"
 *        - "clashes" (or "comments" treated as clashes)
 */

// Apply conditional coloring to all sheets (excluding 'companies lost')
function forceColorAllExistingData() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets();
  
  // Get list of lost companies
  const companiesLost = getCompaniesLost();
  
  let totalProcessed = 0;
  
  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    console.log(`Processing sheet: ${sheetName}`);// Skip 'companies lost' sheet
    
    // Skip the "companies lost" sheet itself
    if (sheetName.toLowerCase() === 'companies lost') {
      console.log('  - Skipped: This is the companies lost sheet');
      return;
    }
    
    // Check if sheet has required columns
    const finalVerdictCol = findColumnByHeader(sheet, 'final verdict');
    const clashesCol = findColumnByHeader(sheet, 'clashes');
    const companyCol = findCompanyColumn(sheet);
    
    if (finalVerdictCol && clashesCol) {
      const lastRow = sheet.getLastRow();
      console.log(`  - Found columns: Final Verdict=${finalVerdictCol}, Clashes=${clashesCol}, Company=${companyCol}`); // Clear colors
      console.log(`  - Last row: ${lastRow}`);
      
      if (lastRow > 1) {
        // Only clear background colors, not all formatting
        sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).setBackground(null);
        
        // Process each row individually
        for (let i = 2; i <= lastRow; i++) {
          const finalVerdictValue = sheet.getRange(i, finalVerdictCol).getValue();
          const clashesValue = sheet.getRange(i, clashesCol).getValue();
          
          // Check if this row contains a lost company
          let isCompanyLost = false;
          if (companyCol && companiesLost.length > 0) {
            const companyName = sheet.getRange(i, companyCol).getValue();
            if (companyName) {
              const companyNameLower = companyName.toString().toLowerCase().trim();
              isCompanyLost = companiesLost.includes(companyNameLower);
            }
          }
          
          console.log(`  - Row ${i}: Final="${finalVerdictValue}", Clashes="${clashesValue}", CompanyLost=${isCompanyLost}`);
          
          // Apply coloring logic with CORRECT priority: Red > Orange > Yellow
          if (finalVerdictValue !== '' && finalVerdictValue !== null && finalVerdictValue !== undefined) {
            sheet.getRange(i, 1, 1, sheet.getLastColumn()).setBackground('#FF6B6B'); // RED (highest priority)
            console.log(`    → Applied RED to row ${i} (Final Verdict filled)`);
          } else if (isCompanyLost) {
            sheet.getRange(i, 1, 1, sheet.getLastColumn()).setBackground('#FF8C00'); // ORANGE (medium priority)
            console.log(`    → Applied ORANGE to row ${i} (Company Lost)`);
          } else if (clashesValue !== '' && clashesValue !== null && clashesValue !== undefined) {
            sheet.getRange(i, 1, 1, sheet.getLastColumn()).setBackground('#FFD93D'); // YELLOW (lowest priority)
            console.log(`    → Applied YELLOW to row ${i} (Clashes filled)`);
          }
        }
        
        totalProcessed++;
      }
    } else {
      console.log(`  - Skipped: Missing required columns`);
    }
  });
  
  SpreadsheetApp.getUi().alert(`Processed ${totalProcessed} sheets. Priority: Final Verdict > Company Lost > Clashes`);
}

// Apply coloring for a specific row in a sheet
function colorSingleRowWithCompanyCheck(sheet, row) {
  const finalVerdictCol = findColumnByHeader(sheet, 'final verdict');
  const clashesCol = findColumnByHeader(sheet, 'clashes');
  const companyCol = findCompanyColumn(sheet);
  
  if (!finalVerdictCol || !clashesCol) return;
  
  const finalVerdictValue = sheet.getRange(row, finalVerdictCol).getValue();
  const clashesValue = sheet.getRange(row, clashesCol).getValue();
  
  // Check if this row contains a lost company
  let isCompanyLost = false;
  if (companyCol) {
    const companyName = sheet.getRange(row, companyCol).getValue();
    if (companyName) {
      const companiesLost = getCompaniesLost();
      const companyNameLower = companyName.toString().toLowerCase().trim();
      isCompanyLost = companiesLost.includes(companyNameLower);
    }
  }
  
  // Clear row background first
  sheet.getRange(row, 1, 1, sheet.getLastColumn()).setBackground(null);
  
  // Apply coloring logic with CORRECT priority: Red > Orange > Yellow
  if (finalVerdictValue !== '' && finalVerdictValue !== null && finalVerdictValue !== undefined) {
    sheet.getRange(row, 1, 1, sheet.getLastColumn()).setBackground('#FF6B6B'); // RED (highest priority)
  } else if (isCompanyLost) {
    sheet.getRange(row, 1, 1, sheet.getLastColumn()).setBackground('#FF8C00'); // ORANGE (medium priority)
  } else if (clashesValue !== '' && clashesValue !== null && clashesValue !== undefined) {
    sheet.getRange(row, 1, 1, sheet.getLastColumn()).setBackground('#FFD93D'); // YELLOW (lowest priority)
  }
}

// Retrieve all company names listed under 'companies lost'
function getCompaniesLost() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  try {
    const companiesLostSheet = spreadsheet.getSheetByName('companies lost');
    if (!companiesLostSheet) {
      console.log('No "companies lost" sheet found');
      return [];
    }
    
    const lastRow = companiesLostSheet.getLastRow();
    if (lastRow <= 1) return []; // No data or only headers
    
    // Get all company names from the first column
    const companyNames = companiesLostSheet.getRange(2, 1, lastRow - 1, 1).getValues()
      .flat()
      .filter(name => name !== '' && name !== null && name !== undefined)
      .map(name => name.toString().toLowerCase().trim());
    
    console.log('Companies lost:', companyNames);
    return companyNames;
    
  } catch (error) {
    console.log('Error getting companies lost:', error);
    return [];
  }
}

// Identify column index based on header name (company-related)
function findCompanyColumn(sheet) {
  const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  for (let i = 0; i < headerRow.length; i++) {
    const cellValue = headerRow[i].toString().toLowerCase().trim();
    
    if (cellValue.includes('company') || cellValue.includes('client') || cellValue.includes('organization')) {
      return i + 1;
    }
  }
  
  return null;
}

// Identify column index by specific header string
function findColumnByHeader(sheet, headerName) {
  const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  for (let i = 0; i < headerRow.length; i++) {
    const cellValue = headerRow[i].toString().toLowerCase().trim();
    
    if (headerName === 'final verdict' && cellValue.includes('final verdict')) {
      return i + 1;
    }
    
    if (headerName === 'clashes' && 
        (cellValue.includes('clashes') || cellValue.includes('comments'))) {
      return i + 1;
    }
  }
  
  return null;
}