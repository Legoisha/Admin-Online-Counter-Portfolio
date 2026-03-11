function processOnlineData() {
  Lib.processOnlineData();
}

function calculateTotalOnline() {
  Lib.calculateTotalOnline();
}

function calculateFinalHours() {
  Lib.calculateFinalHours();
}

function recordTopReporters() {
  Lib.recordTopReporters();
}

function clearResultRange() {
  Lib.clearResultRange();
}

function runCalculateInactiveDays(period) {
  Lib.calculateInactiveDays(period);
}

function clearRangeFormatting() {
  Lib.clearRangeFormatting();
}

function onEdit(e) {
  var sheet = e.source.getActiveSheet();
  var range = e.range;
  var editedRow = range.getRow();
  var editedColumn = range.getColumn();

  if (sheet.getName() === "Онлайн исходный") {
    var o4Value = sheet.getRange("O4").getValue();
    if (o4Value === true) {
      clearRangeFormatting();
    }
  }

  if (sheet.getName() === "Итог" && editedColumn === 14 && editedRow >= 2 && editedRow <= 9) {
    var checkboxValue = range.getValue();

    if (checkboxValue === true) {
      switch (editedRow) {
        case 2:
          processOnlineData();
          break;
        case 4:
          runCalculateInactiveDays('lastWeek');
          break;
        case 5:
          runCalculateInactiveDays('currentWeek');
          break;
        case 6:
          calculateTotalOnline();
          break;
        case 7:
          calculateFinalHours();
          break;
        case 8:
          recordTopReporters();
          break;
        case 9:
          clearResultRange();
          break;
      }

      range.setValue(false);
    }
  }
}
