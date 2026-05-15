/**
 * Shows the remaining daily email quota for the account running the script.
 */
function checkEmailQuota() {
  const quota = MailApp.getRemainingDailyQuota();
  const now = new Date();
  const user = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || 'Unknown User';
  const message = `Remaining emails you can send today: ${quota} (Checked: ${now.toLocaleString()} by ${user})`;

  Logger.log(message);
  SpreadsheetApp.getActiveSpreadsheet().toast(message, 'Email Quota');

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.CONTROL.SHEET);
  if (!sheet) {
    Logger.log("No 'control_panel' sheet found.");
    return;
  }

  sheet.getRange('B4').setValue(`Last quota check: ${now}`);
  sheet.getRange('C4').setValue(`Remaining: ${quota}`);
  sheet.getRange('D4').setValue(`Checked by: ${user}`);
}
