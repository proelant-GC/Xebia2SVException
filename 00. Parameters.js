// Enterprise Settings and Configuration parameters
const CUST_ID = "C03vplepx";
const ORG_PATH = "/Xebia";
const ROOT = "/";
const TRANSFER_ORG = "/Xebia/CloudID/Transferred";
const MASTER_SHEET_ID = "1DmizGv0VVNwFoKdC9A6DDRfcao9EhFvAHxDjlFRpNW4";
const EX_GROUP = "sec_no_2sv_exception@gcompany.nl";
const LOG_STR = "Logs";

// New Enterprise parameters for offboarding
const OFFBOARDING_ACCOUNT = "offboarding_archive@gcompany.nl";

// Cleanup Configuration Parameters
const DAYS_TILL_REMOVE = 90; // Only clean up if suspended AND inactive for at least X days
const CLEANUP_DRY_RUN = true; // If true, only log and report without executing deletes or transfers

// Enterprise runtime limit (30-minute limit; 25-minute safety threshold buffer)
const MAX_RUNTIME_MS = 25 * 60 * 1000; 

/**
 * Simple trigger that runs automatically when the container spreadsheet opens.
 * Dynamically builds UI elements without needing execution authorization.
 */
function onOpen() {
  createMenu();
}

/**
 * Programmatically configures daily timed automation crons and Sunday weekly cleanup tasks.
 */
function setTriggers() {
  try {
    const allTriggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < allTriggers.length; i++) {
      const functionName = allTriggers[i].getHandlerFunction();
      if (functionName !== 'onFormSubmit') {
        ScriptApp.deleteTrigger(allTriggers[i]);
      }
    }
    
    // Schedule synchronized processing tasks
    ScriptApp.newTrigger('listAccounts').timeBased().atHour(1).nearMinute(0).everyDays(1).create();
    ScriptApp.newTrigger('processAccounts').timeBased().atHour(2).nearMinute(0).everyDays(1).create();
    
    // Schedule Sunday weekly cleanup utility
    ScriptApp.newTrigger('cleanupSuspendedAccounts')
      .timeBased()
      .onWeekDay(ScriptApp.WeekDay.SUNDAY)
      .atHour(3)
      .nearMinute(0)
      .create();
    
    logToSheet('INFO', 'Daily crons and Sunday weekly cleanup triggers successfully initialized.');
  } catch (e) {
    console.error('Trigger synchronization failure: ' + e.toString());
  }
}

/**
 * Populates administrative drop-downs directly within Google Sheets UI.
 */
function createMenu() {
  try {
    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    ss.addMenu('🛡️ 2SV Sync Admin', [
      { name: '1. Sync Users to Accounts Sheet', functionName: 'listAccounts' },
      { name: '2. Synchronize Exception Group', functionName: 'processAccounts' },
      { name: '3. Move Root Accounts', functionName: 'moveAccountsfromRoot' },
      { name: '4. Sunday Weekly Account Cleanup', functionName: 'cleanupSuspendedAccounts' },
      { name: 'Reset Checkpoints (Force Start)', functionName: 'forceResetSyncState' }
    ]);
  } catch (e) {
    console.error('Admin menu generation failure: ' + e.toString());
  }
}