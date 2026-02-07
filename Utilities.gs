// Function to find the row index containing "Total Attendance Per Date"
function findTotalAttendanceRow(sheet) {
  var values = sheet.getRange("A:A").getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]).indexOf("Total Attendance Per Date:") != -1) {
      return Number(i + 1);
    }
  }
  return -1;
}

// Function to find the column index containing "Total Attendance Per Person"
function findTotalAttendanceColumn(sheet) {
  var values = sheet.getRange("1:1").getValues();
  for (var i = 0; i < values[0].length; i++) {
    if (String(values[0][i]).indexOf("Total Attendance Per Person:") != -1) {
      return Number(i + 1);
    }
  }
  return -1;
}

// Function to get the column letter from its index
function getColumnLetter(column) {
  var temp, letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}

// Turns [a,b,c] into [[a],[b],[c]] for setValues()
function transposeToColumn_(arr) {
  var out = [];
  for (var i = 0; i < arr.length; i++) out.push([arr[i]]);
  return out;
}
