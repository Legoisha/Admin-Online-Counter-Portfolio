function clearNotesInColumnI() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Итог");
  var entireColumnIRange = sheet.getRange("I3:I");
  entireColumnIRange.clear();
  entireColumnIRange.clearNote();
}

function getLastFilledRowInColumnD() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Итог");
  var values = sheet.getRange("D3:D").getValues();
  for (var i = values.length - 1; i >= 0; i--) {
    if (values[i][0] !== "") {
      return i + 3;
    }
  }
  return 2;
}

function calculateFinalHours() {
  if (!validateDocumentBeforeExecution()) {
    return;
  }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Итог");

  clearNotesInColumnI();

  var lastRowD = getLastFilledRowInColumnD();

  if (lastRowD < 3) {
    return;
  }

  var rangeH = sheet.getRange(3, 8, lastRowD - 2);
  rangeH.setNumberFormat("0.000");

  var timeValues = rangeH.getValues();

  var sourceSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Онлайн исходный");
  var reducedAdmins = sourceSheet.getRange(2, 12, sourceSheet.getLastRow() - 1, 1).getValues();

  for (var i = 0; i < timeValues.length; i++) {
    var nickname = sheet.getRange(i + 3, 4).getValue();
    var timeInHours = timeValues[i][0];

    if (timeInHours === "" || timeInHours === null || isNaN(timeInHours)) {
      continue;
    }

    var norm = 1.0416666667;
    var hasReducedNorm = false;

    for (var j = 0; j < reducedAdmins.length; j++) {
      if (reducedAdmins[j][0] === nickname) {
        norm = 0.8333333333;
        hasReducedNorm = true;
        break;
      }
    }

    var resultCommand = "";
    if (!hasReducedNorm) {
      if (timeInHours < 0.83333333333333) {
        resultCommand = "/vig " + nickname + " +1 итоги недели";
      } else if (timeInHours >= 0.833344907407407 && timeInHours < 1.041655092592590) {
        resultCommand = "/pred " + nickname + " +1 итоги недели";
      } else if (timeInHours >= 1.041666666666670 && timeInHours < 1.249988425925930) {
        resultCommand = " ";
      } else if (timeInHours >= 1.250000000000000 && timeInHours < 1.458321759259260) {
        resultCommand = "/pred " + nickname + " -1 итоги недели";
      } else if (timeInHours >= 1.458333333333330) {
        resultCommand = "/vig " + nickname + " -1 итоги недели";
      }
    } else {
      if (timeInHours < 0.625000000000000) {
        resultCommand = "/vig " + nickname + " +1 итоги недели";
      } else if (timeInHours >= 0.625011574074074 && timeInHours < 0.833321759259259) {
        resultCommand = "/pred " + nickname + " +1 итоги недели";
      } else if (timeInHours >= 0.833333333333333 && timeInHours < 1.041655092592590) {
        resultCommand = " ";
      } else if (timeInHours >= 1.041666666666670 && timeInHours < 1.249988425925930) {
        resultCommand = "/pred " + nickname + " -1 итоги недели";
      } else if (timeInHours >= 1.250000000000000) {
        resultCommand = "/vig " + nickname + " -1 итоги недели";
      }
    }

    if (resultCommand) {
      var resultCell = sheet.getRange(i + 3, 9);
      resultCell.setValue(resultCommand);

      if (hasReducedNorm) {
        resultCell.setNote("Сниженная норма: 20 часов");
      }
    }
  }

  rangeH.setNumberFormat("[h]:mm:ss");
}
