function processOnlineData() {
  if (!validateDocumentBeforeExecution()) {
    return;
  }

  var sheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetSource = sheet.getSheetByName("Онлайн исходный");
  var sheetResult = sheet.getSheetByName("Итог");
  var data = sheetSource
    .getRange(2, 1, sheetSource.getLastRow() - 1, sheetSource.getLastColumn())
    .getValues();
  var resultData = [];
  var levels = [];

  for (var i = 0; i < data.length; i++) {
    var nickname = data[i][0];
    var reports = data[i][3];
    var onlineRaw = data[i][9];

    var totalSeconds = parseOnlineTime(onlineRaw);
    var onlineFormatted = formatSecondsToHHMMSS(totalSeconds);
    resultData.push([nickname, onlineFormatted, reports]);

    var level = data[i][2];
    levels.push([level]);
  }

  if (resultData.length > 0) {
    sheetResult.getRange(3, 4, resultData.length, 3).setValues(resultData);
    sheetResult.getRange(3, 3, levels.length, 1).setValues(levels);
  }

  transferFormatting();
  applyBorders();
}

function parseOnlineTime(onlineRaw) {
  var timeUnits = {
    неделя: 604800,
    дней: 86400,
    дня: 86400,
    день: 86400,
    часов: 3600,
    часа: 3600,
    час: 3600,
    минут: 60,
    минуты: 60,
    минута: 60,
    секунд: 1,
    секунды: 1,
    секунда: 1,
  };

  var totalSeconds = 0;

  if (typeof onlineRaw === 'string') {
    var timeParts = onlineRaw.split(/\s+/);

    for (var i = 0; i < timeParts.length; i += 2) {
      var value = parseInt(timeParts[i], 10);
      var unit = timeParts[i + 1].toLowerCase();

      if (timeUnits[unit]) {
        totalSeconds += value * timeUnits[unit];
      }
    }
  }

  return totalSeconds;
}

function formatSecondsToHHMMSS(totalSeconds) {
  var hours = Math.floor(totalSeconds / 3600);
  var minutes = Math.floor((totalSeconds % 3600) / 60);
  var seconds = totalSeconds % 60;

  return pad(hours) + ':' + pad(minutes) + ':' + pad(seconds);
}

function pad(num) {
  return num < 10 ? "0" + num : num;
}

function transferFormatting() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetSource = sheet.getSheetByName("Онлайн исходный");
  var sheetResult = sheet.getSheetByName("Итог");

  var sourceRange = sheetSource.getRange(2, 12, sheetSource.getLastRow() - 1, 1);
  var sourceNicknames = sourceRange.getValues();
  var sourceBackgrounds = sourceRange.getBackgrounds();

  var resultRange = sheetResult.getRange(3, 4, sheetResult.getLastRow() - 2, 1);
  var resultNicknames = resultRange.getValues();

  for (var i = 0; i < sourceNicknames.length; i++) {
    var sourceNickname = sourceNicknames[i][0].trim();
    var sourceColor = sourceBackgrounds[i][0];

    var foundMatch = false;

    for (var j = 0; j < resultNicknames.length; j++) {
      var resultNickname = resultNicknames[j][0].trim();

      if (sourceNickname === resultNickname) {
        sheetResult.getRange(j + 3, 4).setBackground(sourceColor);
        foundMatch = true;
        break;
      }
    }
  }
}

function applyBorders() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Итог");
  var range = sheet.getRange("C3:C");
  var values = range.getValues();

  var lastRow = sheet.getLastRow();
  var startRow = 3;
  var currentValue = null;
  var blockStart = startRow;

  for (var i = 0; i < values.length; i++) {
    if (startRow + i > lastRow) break;

    if (values[i][0] !== currentValue) {
      if (currentValue !== null) {
        var blockEnd = i + startRow - 1;
        var blockRangeC = sheet.getRange(blockStart, 3, blockEnd - blockStart + 1, 1);
        var blockRangeD = sheet.getRange(blockStart, 4, blockEnd - blockStart + 1, 1);
        var blockRangeE = sheet.getRange(blockStart, 5, blockEnd - blockStart + 1, 1);
        var blockRangeF = sheet.getRange(blockStart, 6, blockEnd - blockStart + 1, 1);

        blockRangeC.setBorder(true, true, true, true, false, false);
        blockRangeD.setBorder(true, true, true, true, false, false);
        blockRangeE.setBorder(true, true, true, true, false, false);
        blockRangeF.setBorder(true, true, true, true, false, false);
      }
      currentValue = values[i][0];
      blockStart = i + startRow;
    }
  }

  if (currentValue !== null) {
    var blockEnd = values.length + startRow - 1;
    if (blockEnd > lastRow) {
      blockEnd = lastRow;
    }
    var blockRangeC = sheet.getRange(blockStart, 3, blockEnd - blockStart + 1, 1);
    var blockRangeD = sheet.getRange(blockStart, 4, blockEnd - blockStart + 1, 1);
    var blockRangeE = sheet.getRange(blockStart, 5, blockEnd - blockStart + 1, 1);
    var blockRangeF = sheet.getRange(blockStart, 6, blockEnd - blockStart + 1, 1);

    blockRangeC.setBorder(true, true, true, true, false, false);
    blockRangeD.setBorder(true, true, true, true, false, false);
    blockRangeE.setBorder(true, true, true, true, false, false);
    blockRangeF.setBorder(true, true, true, true, false, false);
  }
}
