// --- CONFIGURATION ---
const SHEET_NAME = "Dashboard";
const LOG_START_ROW = 5; // The row immediately below your headers
// CHANGE THIS DATE to the Sunday your meal plan started (or whenever you are starting from)
// Format: YYYY-MM-DD
const SEMESTER_START_DATE = new Date("2026-02-08"); 

function addDailyRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  
  // 1. Get Today and strip time (set to midnight)
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // 2. Find the most recent date in the log
  // We check column A starting at LOG_START_ROW
  const lastRow = sheet.getLastRow();
  let lastDateRecorded = null;

  // If there is data, grab the date from the top entry (Row 5)
  // Since we insert at top, Row 5 is always the most recent
  if (lastRow >= LOG_START_ROW) {
    const topDateValue = sheet.getRange(LOG_START_ROW, 1).getValue();
    if (topDateValue instanceof Date) {
      lastDateRecorded = new Date(topDateValue);
      lastDateRecorded.setHours(0, 0, 0, 0);
    }
  }

  // If sheet is empty, default "last date" to yesterday, so we insert today
  if (!lastDateRecorded) {
    lastDateRecorded = new Date(today);
    lastDateRecorded.setDate(today.getDate() - 1);
  }

  // 3. Calculate days missing
  // Difference in milliseconds
  const diffTime = today.getTime() - lastDateRecorded.getTime(); 
  // Difference in days
  const daysMissing = Math.ceil(diffTime / (1000 * 60 * 60 * 24)); 

  if (daysMissing <= 0) {
    console.log("Up to date. No rows added.");
    return;
  }

  // 4. Insert rows for missing days
  // We loop from oldest missing day to today
  // But since we are inserting at the TOP, we should insert TODAY first, 
  // then yesterday, etc., to keep chronological order correct visually 
  // OR insert generic rows and fill them.
  
  // Actually, easiest logic for "Top Insert":
  // We want Today at Row 5. Yesterday at Row 6.
  // So we simply insert 'daysMissing' rows at Row 5.
  sheet.insertRows(LOG_START_ROW, daysMissing);

  const newValues = [];
  
  // Calculate data for the new rows (going backwards from Today)
  for (let i = 0; i < daysMissing; i++) {
    let dateToLog = new Date(today);
    dateToLog.setDate(today.getDate() - i);
    
    // Calculate Week #
    let weekNum = getWeekNumber(dateToLog);
    
    // Create the row: [Date, Week #, Empty Food, Empty Misc]
    newValues.push([dateToLog, weekNum, "", ""]);
  }

  // Write values to the new blank rows
  sheet.getRange(LOG_START_ROW, 1, daysMissing, 4).setValues(newValues);
  
  // 5. Update the "Current Week" cell (E1) to match Today
  const currentWeek = getWeekNumber(today);
  sheet.getRange("E1").setValue(currentWeek);
}

function getWeekNumber(dateObj) {
  const diff = dateObj.getTime() - SEMESTER_START_DATE.getTime();
  // Milliseconds per week
  const oneWeek = 1000 * 60 * 60 * 24 * 7;
  const weekNum = Math.floor(diff / oneWeek) + 1;
  // If before semester starts, return 1; if after 12, return 12 (or 13)
  return Math.max(1, weekNum); 
}