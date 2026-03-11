function calculateTotalOnline() {
  if (!validateDocumentBeforeExecution()) {
    return;
  }

  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetResult = spreadsheet.getSheetByName("Итог");

  var rangeOnline = sheetResult.getRange("E3:E" + sheetResult.getLastRow());
  var rangeInactive = sheetResult.getRange("G3:G" + sheetResult.getLastRow());

  rangeOnline.setNumberFormat("0.000");

  var currentOnline = rangeOnline.getValues();
  var inactiveDays = rangeInactive.getValues();
  var totalOnline = [];

  for (var i = 0; i < currentOnline.length; i++) {
    var onlineHours = currentOnline[i][0];
    var daysInactive = inactiveDays[i][0] || 0;

    if (onlineHours == null || onlineHours === "") {
      onlineHours = 0;
    }

    var additionalTime = (3.5 * daysInactive) / 24;
    var finalOnline = onlineHours + additionalTime;

    totalOnline.push([finalOnline]);
  }

  var rangeTotalOnline = sheetResult.getRange(3, 8, totalOnline.length, 1);
  rangeTotalOnline.setNumberFormat("0.000");

  rangeTotalOnline.setValues(totalOnline);

  rangeOnline.setNumberFormat("[h]:mm:ss");
  rangeTotalOnline.setNumberFormat("[h]:mm:ss");
}
