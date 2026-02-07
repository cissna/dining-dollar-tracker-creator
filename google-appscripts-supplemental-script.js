/**
 * CONFIGURATION
 */
const SHEET_NAME = "Main";
const HEADER_ROW_INDEX = 8; // Row 8 in Excel (1-based index in Apps Script)
// Note: In the python script, headers are at Row 8 (index 7). 
// So in Sheets, that is Row 8. Data starts at Row 9.
const DATA_START_ROW = 9; 

function addMissingDays() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  
  // 1. Find the most recent date logged
  // We look at column A (index 1). We search from the top down or get the max.
  // Since we insert at the top, the newest date should be at DATA_START_ROW.
  
  let lastLoggedDate;
  const topDateValue = sheet.getRange(DATA_START_ROW, 1).getValue();
  
  // Handle case where sheet is empty (only headers)
  if (!topDateValue || topDateValue === "") {
    // If empty, set "last logged" to yesterday so we start today
    // Or set to the Start Date defined in your Python script (Feb 7 2026)
    lastLoggedDate = new Date("2026-02-06T00:00:00"); 
  } else {
    lastLoggedDate = new Date(topDateValue);
  }

  // 2. Determine dates to add (from lastLogged + 1 day UNTIL Today)
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  lastLoggedDate.setHours(0, 0, 0, 0);
  
  // Calculate difference in days
  const diffTime = Math.abs(today - lastLoggedDate);
  const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24)); 
  
  if (diffDays <= 0) {
    console.log("No new days to add.");
    return;
  }

  // 3. Loop to add missing days
  // We want to insert them so that the NEWEST date ends up at the TOP (Row 9)
  // So we loop chronologically, but always insert at row 9.
  
  for (let i = 1; i <= diffDays; i++) {
    // Calculate the date to add
    let dateToAdd = new Date(lastLoggedDate);
    dateToAdd.setDate(lastLoggedDate.getDate() + i);
    
    // Stop if we went past today (safety check)
    if (dateToAdd > today) break;

    // Insert a new blank row at the top of the log (pushing data down)
    sheet.insertRowBefore(DATA_START_ROW);
    
    // Fill in the Date
    sheet.getRange(DATA_START_ROW, 1).setValue(dateToAdd);
    
    // Fill in the Week Number Formula
    // Formula: =IFERROR(VLOOKUP(A9, Config!A:C, 3, TRUE), "-")
    // We use R1C1 notation or A1 notation relative to the row
    const rowNum = DATA_START_ROW;
    sheet.getRange(rowNum, 2).setFormula(`=IFERROR(VLOOKUP(A${rowNum}, Config!A:C, 3, TRUE), "-")`);
    
    // Optional: Set default 0 or blank for money columns
    // sheet.getRange(rowNum, 3).setValue(0); // Food
    // sheet.getRange(rowNum, 4).setValue(0); // Misc
  }
}