function clearResultRange() {
  if (!validateDocumentBeforeExecution()) {
    return;
  }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Итог");
  var rangesToClear = ["C3:I", "K3:K5"];

  rangesToClear.forEach(function(rangeStr) {
    var range = sheet.getRange(rangeStr);
    range.clearContent();
    range.clearNote();
    range.setBorder(false, false, false, false, false, false);
    range.setBackground(null);
    range.setFontColor(null);
  });
}

function clearRangeFormatting() {
  if (!validateDocumentBeforeExecution()) {
    return;
  }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Онлайн исходный");
  var range = sheet.getRange("A2:K");

  range.clear({ contentsOnly: false, formatOnly: true });
  range.clearContent();
  range.setBackground(null);
  range.setFontColor(null);

  sheet.getRange("O4").setValue(false);
}
