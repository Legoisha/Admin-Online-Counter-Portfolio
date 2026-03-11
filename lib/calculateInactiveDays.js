function calculateInactiveDays(period) {
  if (!validateDocumentBeforeExecution()) {
    return;
  }

  var sheetInactive = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Неактивы");
  var sheetResult = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Итог");
  sheetResult.getRange("G3:G" + sheetResult.getLastRow()).clearContent();
  var inactiveData = sheetInactive.getRange(1, 1, sheetInactive.getLastRow(), 5).getValues();
  var inactiveDaysMap = {};
  var today = new Date();

  var startOfCurrentWeek = new Date(today);
  startOfCurrentWeek.setDate(today.getDate() - (today.getDay() === 0 ? 6 : today.getDay() - 1));
  startOfCurrentWeek.setHours(0, 0, 0, 0);

  var endOfCurrentWeek = new Date(today);
  endOfCurrentWeek.setDate(today.getDate() + (today.getDay() === 0 ? 0 : 7 - today.getDay()));
  endOfCurrentWeek.setHours(23, 59, 59, 999);

  var startOfLastWeek = new Date(startOfCurrentWeek);
  startOfLastWeek.setDate(startOfLastWeek.getDate() - 7);
  startOfLastWeek.setHours(0, 0, 0, 0);

  var endOfLastWeek = new Date(endOfCurrentWeek);
  endOfLastWeek.setDate(endOfLastWeek.getDate() - 7);
  endOfLastWeek.setHours(23, 59, 59, 999);

  for (var i = 0; i < inactiveData.length; i++) {
    var nickname = inactiveData[i][0];
    var startDate = new Date(inactiveData[i][1]);
    var endDate = new Date(inactiveData[i][2]);
    var status = inactiveData[i][4];

    if (typeof status === "string" && status.includes("Одобрена")) {
      if (!isNaN(startDate) && !isNaN(endDate)) {
        var rangeStart, rangeEnd;

        if (period === "lastWeek") {
          rangeStart = startOfLastWeek;
          rangeEnd = endOfLastWeek;
        } else if (period === "currentWeek") {
          rangeStart = startOfCurrentWeek;
          rangeEnd = endOfCurrentWeek;
        }

        if (startDate <= rangeEnd && endDate >= rangeStart) {
          var effectiveStartDate = new Date(Math.max(startDate, rangeStart));
          var effectiveEndDate = new Date(Math.min(endDate, rangeEnd));

          if (effectiveEndDate >= effectiveStartDate) {
            var daysInactive = Math.floor((effectiveEndDate - effectiveStartDate) / (1000 * 60 * 60 * 24)) + 1;
            inactiveDaysMap[nickname] = (inactiveDaysMap[nickname] || 0) + daysInactive;
          }
        }
      }
    }
  }

  var resultData = [];
  for (var nickname in inactiveDaysMap) {
    resultData.push([nickname, inactiveDaysMap[nickname]]);
  }

  if (resultData.length > 0) {
    var range = sheetResult.getRange("D3:D" + sheetResult.getLastRow()).getValues();
    for (var j = 0; j < range.length; j++) {
      var name = range[j][0];
      if (inactiveDaysMap[name]) {
        sheetResult.getRange(j + 3, 7).setValue(inactiveDaysMap[name]);
      }
    }
  } else {
    sheetResult.getRange(3, 7, sheetResult.getLastRow(), 2).clearContent();
  }
}
