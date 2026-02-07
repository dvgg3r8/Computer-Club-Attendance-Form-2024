function clearDataWithConfirmation() {
  var response = Browser.msgBox(
    "Confirmation",
    "Are you sure you would like to clear all data? This will also clear all the data in the Snacks and Fees Spreadsheets as well as all of the responses on the Initial Form",
    Browser.Buttons.YES_NO
  );
  if (response == "yes") clearData();
}

function clearData() {
  var Spreadsheet = SpreadsheetApp.openById("1d-Gk0PFZN3_W60W2ZJANH0y6ur52o4Sb2nJmGJsyoYM");
  var sheet = Spreadsheet.getSheetByName("Attendance");

  var num = Number(findTotalAttendanceRow(sheet));
  var rowToDelete = sheet.getRange(2, 1, Number(findTotalAttendanceRow(sheet) - 2), sheet.getLastColumn());
  rowToDelete.clearContent();
  rowToDelete.removeCheckboxes();

  var attendanceRow = sheet.getRange((Number(findTotalAttendanceRow(sheet))), 1, 1, sheet.getLastColumn());
  attendanceRow.copyTo(sheet.getRange(3, 1, 1, sheet.getLastColumn()));
  if (num != 3) {
    attendanceRow.clearContent();
    attendanceRow.removeCheckboxes();
  }

  var SnacksSheet = Spreadsheet.getSheetByName("Snacks");
  SnacksSheet.getRange("A2:B" + (SnacksSheet.getLastRow() + 1)).removeCheckboxes();
  SnacksSheet.getRange("A2:B" + (SnacksSheet.getLastRow() + 1)).clearContent();

  var FeesSheet = Spreadsheet.getSheetByName("Fees");
  FeesSheet.getRange("A2:B" + (FeesSheet.getLastRow() + 1)).removeCheckboxes();
  FeesSheet.getRange("A2:B" + (FeesSheet.getLastRow() + 1)).clearContent();

  var ifrSheet = Spreadsheet.getSheetByName("Initial Form Responses");
  ifrSheet.getRange(2, 1, ifrSheet.getLastRow(), ifrSheet.getLastColumn()).clearContent();
}

function deleteColumnsWithConfirmation() {
  var numColumns = Browser.inputBox("Number of Dates", "How many of the last dates would you like to delete?", Browser.Buttons.OK_CANCEL);
  if (numColumns !== "" && numColumns !== null) {
    for (var i = 0; i < parseInt(numColumns); i++) deleteColumns();
  }
}

function deleteColumns() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var lastColumn = sheet.getLastColumn();

  for (var column = lastColumn; column > 1; column--) {
    var cellValue = sheet.getRange("A1").offset(0, column - 1).getValue();
    if (cellValue !== "" && String(cellValue).indexOf("Total Attendance Per Person:") == -1) {
      sheet.deleteColumn(column);
      break;
    }
  }
}

function addColumnsWithConfirmation() {
  var numColumns = Browser.inputBox("Number of Dates", "How many dates would you like to add?", Browser.Buttons.OK_CANCEL);
  if (numColumns !== "" && numColumns !== null) {
    for (var i = 0; i < parseInt(numColumns); i++) addColumnAndInsertDate();
  }
}

function addColumnAndInsertDate() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  var totalAttendanceColumn = -1;
  var totalAttendanceRowIndex = -1;

  for (var column = 0; column < values[0].length; column++) {
    if (String(values[0][column]).indexOf("Total Attendance Per Person:") !== -1) {
      totalAttendanceColumn = column;
      break;
    }
  }

  for (var row = 0; row < values.length; row++) {
    if (String(values[row][0]).indexOf("Total Attendance Per Date:") !== -1) {
      totalAttendanceRowIndex = row;
      break;
    }
  }

  if (totalAttendanceColumn !== -1 && totalAttendanceRowIndex !== -1) {
    sheet.insertColumnBefore(totalAttendanceColumn);
    sheet.getRange(1, totalAttendanceColumn).setValue("[Insert Date Here]");

    var countIfRow = totalAttendanceRowIndex + 1;
    var countIfColumn = totalAttendanceColumn - 1;

    var countIfFormula =
      '=COUNTIF(INDIRECT(ADDRESS(2, COLUMN(), 4) & ":" & ADDRESS(ROW() - 1, COLUMN(), 4)), TRUE) + ' +
      'COUNTIF(INDIRECT(ADDRESS(ROW() + 1, COLUMN(), 4) & ":" & ADDRESS(ROWS($A:$Z), COLUMN(), 4)), TRUE)';

    sheet.getRange(countIfRow, countIfColumn + 1).setFormula(countIfFormula);
  } else {
    Browser.msgBox("Error", "Column containing 'Total Attendance Per Person:' or row containing 'Total Attendance Per Date' not found.", Browser.Buttons.OK);
  }
}

function deleteSpecificDate() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Attendance");

  var dateToDelete = (Browser.inputBox("What date would you like to delete?", "Format: MM/DD", Browser.Buttons.OK_CANCEL)).replace(/^\s+|\s+$/g, '');
  if (dateToDelete === "cancel") return;

  var dateRegex = /^(0?[1-9]|1[0-2])\/(0?[1-9]|[12][0-9]|3[01])$/;
  if (!dateToDelete.match(dateRegex)) {
    Browser.msgBox("Invalid date format! Please use the format MM/DD.");
    return;
  }

  var formattedDateToDelete = new Date(dateToDelete).toLocaleDateString('en-US', { month: '2-digit', day: '2-digit' });
  if (isNaN(new Date(formattedDateToDelete))) return;

  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var columnIndexToDelete = -1;

  for (var i = 0; i < headers.length; i++) {
    var headerDate = new Date(headers[i]).toLocaleDateString('en-US', { month: '2-digit', day: '2-digit' });
    if (headerDate === formattedDateToDelete) {
      columnIndexToDelete = i + 1;
      break;
    }
  }

  if (columnIndexToDelete !== -1) {
    sheet.deleteColumn(columnIndexToDelete);
    Browser.msgBox("Column for " + formattedDateToDelete + " deleted successfully!");
  } else {
    Browser.msgBox("Column for " + formattedDateToDelete + " not found!");
  }
}

function deleteSpecificName() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Attendance");
  var form = FormApp.openById('1O5gcEKJDaO15pwfMBhabH6CO1qI2iVs-hQNfkjAy2F0');

  var nameToDelete = (Browser.inputBox("Which name would you like to delete? This will delete the name in the Attendance, Snacks, and Fees sheet as well as the Initial Form Response"));
  if (nameToDelete === "cancel" || nameToDelete === "") return;

  nameToDelete = nameToDelete.toLowerCase().replace(/^\s+|\s+$/g, '');
  var fname = nameToDelete.substring(0, nameToDelete.indexOf(" "));
  var lname = nameToDelete.substring(nameToDelete.indexOf(" ") + 1);

  var ifr = ss.getSheetByName("Initial Form Responses");
  var ifrvalues = ifr.getRange(2, 1, ifr.getLastRow() - 1, ifr.getLastColumn()).getValues();
  for (var k = 0; k < ifrvalues.length; k++) {
    if (ifrvalues[k][1].toString().toLowerCase() == fname && ifrvalues[k][2].toString().toLocaleLowerCase() == lname) {
      ifr.deleteRow(k + 2);
    }
  }

  var snacksSheet = ss.getSheetByName("Snacks");
  var snacksValues = snacksSheet.getRange("A1:A" + snacksSheet.getLastRow()).getValues();
  for (var s = 0; s < snacksValues.length; s++) {
    if (snacksValues[s][0].toString().toLowerCase() === nameToDelete) {
      snacksSheet.deleteRow(s + 1);
    }
  }

  var FeesSheet = ss.getSheetByName("Fees");
  var FeesValues = FeesSheet.getRange("A1:A" + FeesSheet.getLastRow()).getValues();
  for (var f = 0; f < FeesValues.length; f++) {
    if (FeesValues[f][0].toString().toLowerCase() === nameToDelete) {
      FeesSheet.deleteRow(f + 1);
    }
  }

  var lastRow = sheet.getLastRow();
  var values = sheet.getRange("A1:A" + lastRow).getValues();

  for (var i = 0; i < values.length; i++) {
    if (values[i][0].toString().toLowerCase() === nameToDelete) {
      var rowToDelete = sheet.getRange(i + 1, 1, 1, sheet.getLastColumn());
      rowToDelete.clearContent();
      rowToDelete.removeCheckboxes();

      for (var j = i; j < lastRow - 1; j++) {
        var rangeToMove = sheet.getRange(j + 2, 1, 1, sheet.getLastColumn());
        var destination = sheet.getRange(j + 1, 1, 1, sheet.getLastColumn());
        rangeToMove.copyTo(destination);
        rangeToMove.clearContent();
      }
      break;
    }
  }
}
