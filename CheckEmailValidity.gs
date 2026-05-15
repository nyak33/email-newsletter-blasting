/**
 * Checks email syntax in the configured recipient sheet.
 *
 * Looks for:
 * - Email column: "Email"
 * - Result column: "Email Status"
 */
function checkEmailValidity() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getConfiguredRecipientSheet_(spreadsheet);

  if (!sheet) {
    Logger.log('No recipient sheet found. Check control_panel!B12.');
    return;
  }

  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) {
    Logger.log('No recipient rows found.');
    return;
  }

  const headers = values[0].map((header) => safeString(header));
  const emailColIndex = headers.indexOf('Email');
  const statusColIndex = headers.indexOf('Email Status');

  if (emailColIndex === -1) {
    Logger.log("No 'Email' column found.");
    return;
  }

  if (statusColIndex === -1) {
    Logger.log("No 'Email Status' column found.");
    return;
  }

  let totalChecked = 0;
  let totalValid = 0;
  let totalInvalid = 0;
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

  for (let rowIndex = 1; rowIndex < values.length; rowIndex++) {
    const email = safeString(values[rowIndex][emailColIndex]);
    if (!email) continue;

    totalChecked++;

    const isValid = emailRegex.test(email);
    const result = isValid ? '' : 'Invalid';
    const rowNumber = rowIndex + 1;

    sheet.getRange(rowNumber, statusColIndex + 1).setValue(result);
    sheet.getRange(rowNumber, emailColIndex + 1).setFontColor(isValid ? 'black' : 'red');

    if (isValid) {
      totalValid++;
    } else {
      totalInvalid++;
    }
  }

  const summary = `Email check complete: ${totalChecked} checked, ${totalValid} valid, ${totalInvalid} invalid.`;
  Logger.log(summary);
  spreadsheet.toast(summary, 'Email Validation');
}

function getConfiguredRecipientSheet_(spreadsheet) {
  const controlSheet = spreadsheet.getSheetByName(CFG.CONTROL.SHEET);

  if (controlSheet) {
    const sheetName = safeString(controlSheet.getRange(CFG.CONTROL.INPUT_SHEET).getValue());
    if (sheetName) {
      const configuredSheet = spreadsheet.getSheetByName(sheetName);
      if (configuredSheet) return configuredSheet;
    }
  }

  return spreadsheet.getSheetByName('recipients') || spreadsheet.getSheetByName('blast_list');
}
