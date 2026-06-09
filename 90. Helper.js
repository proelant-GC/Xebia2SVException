/**
 * Safely parses targeted columns from 2D range arrays.
 * * @param {Array<Array>} arr Base multidimensional array
 * @param {number} col Specific column coordinate index
 */
function getCol(arr, col) {
  const column = [];
  for (let i = 0; i < arr.length; i++) {
    if (arr[i] && arr[i][col] !== undefined) {
      const val = String(arr[i][col]).trim().toLowerCase();
      if (val) {
        column.push(val);
      }
    }
  }
  return column;
}

/**
 * Central transaction system tracking security changes inside an audit sheet.
 */
function logToSheet(level, message, details = "") {
  try {
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    let logSheet = ss.getSheetByName(LOG_STR);
    if (!logSheet) {
      logSheet = ss.insertSheet(LOG_STR);
      logSheet.appendRow(["Timestamp", "Level", "Message", "Details"]);
      logSheet.getRange("A1:D1").setFontWeight("bold").setBackground("#EAEEF3");
      logSheet.setFrozenRows(1);
    }
    const timestamp = new Date();
    logSheet.appendRow([timestamp, level, message, details]);
    console.log(`[${level}] ${message} ${details ? "(" + details + ")" : ""}`);
  } catch (e) {
    console.error("Critical Failure in logger: " + e.toString());
  }
}

/**
 * Creates dynamic time-delayed single triggers to automatically resume a paused sync.
 */
function scheduleResumeTrigger() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    const triggerRegistered = triggers.some(t => t.getHandlerFunction() === 'resumeProcessAccounts');
    
    if (!triggerRegistered) {
      ScriptApp.newTrigger('resumeProcessAccounts')
        .timeBased()
        .after(5 * 60 * 1000) // Scheduled execution delay: 5 minutes
        .create();
      logToSheet('INFO', 'System approaching resource constraints. Registration for dynamic retry trigger complete.');
    }
  } catch (e) {
    logToSheet('ERROR', 'Dynamic checkpoint activation exception', e.toString());
  }
}

/**
 * Receives dyn-cron actions, deletes single-use triggers, and resumes execution.
 */
function resumeProcessAccounts() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let trigger of triggers) {
      if (trigger.getHandlerFunction() === 'resumeProcessAccounts') {
        ScriptApp.deleteTrigger(trigger);
      }
    }
    logToSheet('INFO', 'Resuming sync process from automated checkpoint...');
    processAccounts();
  } catch (e) {
    logToSheet('ERROR', 'Error handling automated resumption sequence', e.toString());
  }
}