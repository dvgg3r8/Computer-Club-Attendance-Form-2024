function onFormSubmit(e) { 
  const sh = e.range.getSheet();
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  if (sh.getName() == "Initial Form") {

    var response = e.values;
    var cshs = e.values[6];
    var leader = e.values[7];

    var sheet = spreadsheet.getSheetByName("Initial Form Responses");
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, 1, response.length).setValues([response]);

    var fullName = `${(e.values[1]).replace(/^\s+|\s+$/g, '')} ${(e.values[2]).replace(/^\s+|\s+$/g, '')}`;
    sh.getRange(e.range.rowStart, 4).setValue(fullName);

    var attendance = spreadsheet.getSheetByName("Attendance");
    var snacks = spreadsheet.getSheetByName("Snacks");
    var fees = spreadsheet.getSheetByName("Fees");

    // Next available row Attendance (column A)
    var rangeA = attendance.getRange("A:A").getValues();
    var nextRowAttendance = rangeA.findIndex(row => row[0] === "") + 1;

    // Next available row Snacks (column B values but writing into col A in your code)
    var rangeB = snacks.getRange("B:B").getValues();
    var nextRowSnacks = rangeB.findIndex(row => row[0] === "") + 1;

    // Next available row Fees (column B values but writing into col A in your code)
    var rangeB2 = fees.getRange("B:B").getValues();
    var nextRowFees = rangeB2.findIndex(row => row[0] === "") + 1;

    var dateRange = attendance.getRange(1, 2, 1, attendance.getLastColumn() - 1);
    var dates = dateRange.getValues()[0];

    // Names + color coding
    var attendanceName = attendance.getRange(nextRowAttendance, 1);
    attendanceName.setValue(fullName);
    setRoleColor_(attendanceName, cshs, leader);

    var snacksName = snacks.getRange(nextRowSnacks, 1);
    snacksName.setValue(fullName);
    setRoleColor_(snacksName, cshs, leader);

    var feesName = fees.getRange(nextRowFees, 1);
    feesName.setValue(fullName);
    setRoleColor_(feesName, cshs, leader);

    // Total attendance per person column
    var totalAttendanceColumn = findTotalAttendanceColumn(attendance);
    var totalAttendanceRange = attendance.getRange(nextRowAttendance, totalAttendanceColumn);

    // Insert checkboxes for each date column
    for (var i = 0; i < dates.length; i++) {
      if (dates[i] !== "" && String(dates[i]).indexOf("Total Attendance Per Person") == -1) {
        var checkboxRange = attendance.getRange(nextRowAttendance, i + 2);
        checkboxRange.insertCheckboxes();
        setRoleColor_(checkboxRange, cshs, leader);
      }
    }

    // Formula for total attendance per person
    var row = totalAttendanceRange.getRow();
    var formula = '=COUNTIF(INDIRECT(ADDRESS(' + row + ', 2) & ":" & ADDRESS(' + row + ', COLUMN()-1)), TRUE)';
    totalAttendanceRange.setFormula(formula);
    setRoleColor_(totalAttendanceRange, cshs, leader);

    // Snacks checkbox
    var snacksCheckboxRange = snacks.getRange(nextRowSnacks, 2);
    snacksCheckboxRange.insertCheckboxes();
    setRoleColor_(snacksCheckboxRange, cshs, leader);

    // Fees checkbox
    var feesCheckboxRange = fees.getRange(nextRowFees, 2);
    feesCheckboxRange.insertCheckboxes();
    setRoleColor_(feesCheckboxRange, cshs, leader);

    // Shift "Total Attendance Per Date" title down by 1 row
    var titleRow = 3;
    var titleRange = attendance.getRange("A:A").createTextFinder("Total Attendance Per Date").findNext();
    if (titleRange) titleRow = titleRange.getRow();

    var totalAttendanceTitle = attendance.getRange(titleRow, 1, 1, spreadsheet.getLastColumn());
    var targetRange = attendance.getRange(titleRow + 1, 1, 1, spreadsheet.getLastColumn());
    totalAttendanceTitle.copyTo(targetRange);
    totalAttendanceTitle.clearContent();
    totalAttendanceTitle.setFontWeight("normal");

  } else if (sh.getName() == "Everyday Attendance Form") {

    var submittedEmail = e.namedValues['Email Address'][0];
    var formTimestamp = e.namedValues['Timestamp'][0];

    var ifr = spreadsheet.getSheetByName("Initial Form Responses");
    var ifrvalues = ifr.getRange(2, 1, ifr.getLastRow() - 1, ifr.getLastColumn()).getValues();

    var name = null;
    for (var k = 0; k < ifrvalues.length; k++) {
      if (
        ifrvalues[k][3].toString().toLowerCase() == submittedEmail ||
        ifrvalues[k][4].toString().toLowerCase() == submittedEmail
      ) {
        name = (ifrvalues[k][1].toString() + " " + ifrvalues[k][2].toString()).toLowerCase();
        break;
      }
    }
    if (!name) return;

    var formattedDate = new Date(formTimestamp).toLocaleDateString('en-US', { month: '2-digit', day: '2-digit' });

    var spreedSheet = SpreadsheetApp.openById("1d-Gk0PFZN3_W60W2ZJANH0y6ur52o4Sb2nJmGJsyoYM");
    var attendanceSheet = spreedSheet.getSheetByName("Attendance");

    var firstcolumn = attendanceSheet.getRange(1, 1, attendanceSheet.getLastRow(), 1).getValues();
    var nameFinder = -1;
    for (var i = 0; i < firstcolumn.length; i++) {
      if ((firstcolumn[i][0]).toString().toLowerCase() == name) {
        nameFinder = i + 1;
        break;
      }
    }
    if (nameFinder === -1) return;

    var firstrow = attendanceSheet.getRange(1, 1, 1, attendanceSheet.getLastColumn()).getValues()[0];
    var dateFinder = -1;
    for (var j = 0; j < firstrow.length; j++) {
      var headerDate = new Date(firstrow[j]).toLocaleDateString('en-US', { month: '2-digit', day: '2-digit' });
      if (headerDate === formattedDate) {
        dateFinder = j + 1;
        break;
      }
    }
    if (dateFinder === -1) return;

    attendanceSheet.getRange(nameFinder, dateFinder).setValue(true);
  }
}

/**
 * Internal helper: apply your role colors consistently.
 * cshs/leader are expected to be "Yes"/"No".
 */
function setRoleColor_(range, cshs, leader) {
  if (cshs == "Yes" && leader == "Yes") {
    range.setFontColor("#c80be6");
  } else if (cshs == "Yes") {
    range.setFontColor("#0000FF");
  } else if (leader == "Yes") {
    range.setFontColor("#ff0000");
  }
}
