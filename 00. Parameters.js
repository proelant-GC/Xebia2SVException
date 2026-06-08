const CUST_ID = "C03vplepx";
const ORG_PATH = "/Xebia";
const ROOT = "/"
const TRANSFER_ORG = "/Xebia/CloudID/Transferred";
const MASTER_SHEET_ID = "1DmizGv0VVNwFoKdC9A6DDRfcao9EhFvAHxDjlFRpNW4"
const EX_GROUP = "sec_no_2sv_exception@gcompany.nl";


function setTriggers()
{
  // Loop over all existing triggers & remove
  var allTriggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < allTriggers.length; i++) 
  {
    var trigger = allTriggers[i].getHandlerFunction();
    if (trigger != 'onFormSubmit') {ScriptApp.deleteTrigger(allTriggers[i]);}
  }
  // Add the triggers 
  ScriptApp.newTrigger('listAccounts').timeBased().atHour(1).nearMinute(0).everyDays(1).create();
  ScriptApp.newTrigger('processAccounts').timeBased().atHour(2).nearMinute(0).everyDays(1).create();
  ScriptApp.newTrigger('createMenu').forSpreadsheet(MASTER_SHEET_ID).onOpen().create();
}
