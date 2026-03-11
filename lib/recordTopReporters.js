function recordTopReporters() {
  if (!validateDocumentBeforeExecution()) {
    return;
  }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Итог");

  var rangeNicknames = sheet.getRange("D3:D" + sheet.getLastRow());
  var rangeReports = sheet.getRange("F3:F" + sheet.getLastRow());

  var nicknames = rangeNicknames.getValues();
  var reports = rangeReports.getValues();

  var admins = [];

  for (var i = 0; i < nicknames.length; i++) {
    if (nicknames[i][0] && reports[i][0]) {
      admins.push({
        nickname: nicknames[i][0],
        reportCount: reports[i][0],
      });
    }
  }

  admins.sort(function(a, b) {
    return b.reportCount - a.reportCount;
  });

  var topReporters = [];
  for (var i = 0; i < Math.min(3, admins.length); i++) {
    topReporters.push([admins[i].nickname + " (" + admins[i].reportCount + ")"]);
  }

  sheet.getRange("K3:K5").clearContent();

  sheet.getRange("K3:K" + (3 + topReporters.length - 1)).setValues(topReporters);
}
