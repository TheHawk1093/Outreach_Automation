/**
 * normalizeORMToNewSheet()
 * ------------------------------------------------
 * Reads company data from "ORM" sheet, normalizes:
 * - Company Valuation → Million USD
 * - Average CTC → LPA (INR)
 * Writes results to "ORM - Normalized" with two extra
 * columns for the normalized values.
 * 
 * Steps:
 * 1. Read original data
 * 2. Create/replace "ORM - Normalized" sheet
 * 3. Normalize valuation & CTC
 * 4. Write updated data
 */

function normalizeORMToNewSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();// Active spreadsheet
  const originalSheet = ss.getSheetByName("ORM");// Source sheet
  const data = originalSheet.getDataRange().getValues();
  const headers = data[0];

  const valIdx = headers.indexOf("Company Valuation");// Valuation col index
  const ctcIdx = headers.indexOf("Average CTC");// CTC col index

  const newHeaders = [...headers, "Company Valuation (M USD)", "Average CTC (LPA)"];
  const newSheetName = "ORM - Normalized";
  
  // Delete if already exists
  const existingSheet = ss.getSheetByName(newSheetName);
  if (existingSheet) ss.deleteSheet(existingSheet);

  const newSheet = ss.insertSheet(newSheetName);
  newSheet.getRange(1, 1, 1, newHeaders.length).setValues([newHeaders]);

  const output = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const newRow = [...row];

    // --- Normalize Company Valuation ---
    let valRaw = (row[valIdx] || "").toString().toLowerCase();
    let valClean = parseFloat(valRaw.replace(/[^\d.]/g, '')) || 0;
    let valuationMUSD = "";

    if (valRaw.includes("inr") && valRaw.includes("cr")) {
      valuationMUSD = (valClean * 10) / 83;
    } else if (valRaw.includes("billion usd")) {
      valuationMUSD = valClean * 1000;
    } else if (valRaw.includes("m usd") || valRaw.includes("million usd")) {
      valuationMUSD = valClean;
    } else if (!isNaN(valClean)) {
      if (valClean <= 99) {
        valuationMUSD = (valClean * 0.1) / 83; // INR Lakhs
      } else {
        valuationMUSD = (valClean * 10) / 83;  // INR Cr
      }
    }

    // --- Normalize Average CTC ---
    let ctcRaw = (row[ctcIdx] || "").toString().toLowerCase();
    let ctcClean = parseFloat(ctcRaw.replace(/[^\d.]/g, '')) || 0;
    let ctcLPA = "";

    if (ctcRaw.includes("usd") || ctcRaw.includes("$")) {
      ctcLPA = (ctcClean * 83) / 100000;
    } else if (ctcRaw.includes("eur") || ctcRaw.includes("€")) {
      ctcLPA = (ctcClean * 90) / 100000;
    } else {
      ctcLPA = ctcClean;
    }

    newRow.push(Math.round(valuationMUSD * 100) / 100 || "");
    newRow.push(Math.round(ctcLPA * 100) / 100 || "");

    output.push(newRow);
  }

  newSheet.getRange(2, 1, output.length, newHeaders.length).setValues(output);
  newSheet.autoResizeColumns(1, newHeaders.length);
}
