function emailBot() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var attendance = ss.getSheetByName("Attendance");

  var date = (Browser.inputBox(
    "Send Attendance Reminder",
    "Enter the nearest upcoming computer club date. This will check to see if who wasn't present the last 2 meetings before that date and send them an email (Format: MM/DD)",
    Browser.Buttons.OK_CANCEL
  )).replace(/^\s+|\s+$/g, '');

  if (date === "cancel") return;

  var dateRegex = /^(0?[1-9]|1[0-2])\/(0?[1-9]|[12][0-9]|3[01])$/;
  if (!date.match(dateRegex)) {
    Browser.msgBox("Invalid date format! Please use the format MM/DD.");
    return;
  }

  var formattedDate = new Date(date).toLocaleDateString('en-US', { month: '2-digit', day: '2-digit' });
  if (isNaN(new Date(formattedDate))) return;

  var headers = attendance.getRange(1, 1, 1, attendance.getLastColumn()).getValues()[0];
  var columnIndex = -1;

  for (var i = 0; i < headers.length; i++) {
    var headerDate = new Date(headers[i]).toLocaleDateString('en-US', { month: '2-digit', day: '2-digit' });
    if (headerDate === formattedDate) {
      columnIndex = i;
      break;
    }
  }
  if (columnIndex === -1) return;

  var fnames = [];
  var lnames = [];
  var values = attendance.getRange(1, 1, attendance.getLastRow(), attendance.getLastColumn()).getValues();

  for (var r = 0; r < values.length; r++) {
    if ((values[r][columnIndex - 1]) === false && (values[r][columnIndex - 2]) === false) {
      var name = values[r][0].toString();
      var fname = name.substring(0, name.indexOf(" "));
      var lname = name.substring(name.indexOf(" ") + 1);
      fnames.push(fname);
      lnames.push(lname);
    }
  }

  var ifr = ss.getSheetByName("Initial Form Responses");
  var ifrvalues = ifr.getRange(2, 1, ifr.getLastRow() - 1, ifr.getLastColumn()).getValues();

  for (var k = 0; k < ifrvalues.length; k++) {
    if (
      (fnames.indexOf(ifrvalues[k][1]) != -1) &&
      (lnames.indexOf(ifrvalues[k][2]) != -1) &&
      (fnames.indexOf(ifrvalues[k][1]) == lnames.indexOf(ifrvalues[k][2]))
    ) {
      var pemail = ifrvalues[k][3].toString();
      var semail = ifrvalues[k][4].toString();
      var subject = "Attendance Reminder";
      var body = "Dear " + ifrvalues[k][1].toString() + " " + ifrvalues[k][2].toString() +
        ",\n\nThis is a friendly reminder that we have computer club every Friday! Please plan to attend our next meeting!\n\nRegards,\nComputer Club Officers";

      MailApp.sendEmail({ to: pemail, subject: subject, body: body });
      MailApp.sendEmail({ to: semail, subject: subject, body: body });
    }
  }
}

function SnacksReminderWithConformation() {
  var response = Browser.msgBox(
    "Confirmation",
    "Are you sure you would like to send a snack reminder? This will email all members on both their school and personal email to being in snacks",
    Browser.Buttons.YES_NO
  );
  if (response == "yes") snacksReminder();
}

function snacksReminder() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var snacks = ss.getSheetByName("Snacks");

  var fnames = [];
  var lnames = [];
  var values = snacks.getRange(2, 1, snacks.getLastRow(), snacks.getLastColumn()).getValues();

  for (var i = 0; i < values.length; i++) {
    if ((values[i][1]) == false) {
      var name = values[i][0].toString();
      var fname = name.substring(0, name.indexOf(" "));
      var lname = name.substring(name.indexOf(" ") + 1);
      fnames.push(fname);
      lnames.push(lname);
    }
  }

  var ifr = ss.getSheetByName("Initial Form Responses");
  var ifrvalues = ifr.getRange(2, 1, ifr.getLastRow() - 1, ifr.getLastColumn()).getValues();

  for (var k = 0; k < ifrvalues.length; k++) {
    if (
      (fnames.indexOf(ifrvalues[k][1]) != -1) &&
      (lnames.indexOf(ifrvalues[k][2]) != -1) &&
      (fnames.indexOf(ifrvalues[k][1]) == lnames.indexOf(ifrvalues[k][2]))
    ) {
      var pemail = ifrvalues[k][3].toString();
      var semail = ifrvalues[k][4].toString();
      var subject = "Fees Reminder";
      var body = "Dear " + ifrvalues[k][1].toString() + " " + ifrvalues[k][2].toString() +
        ",\n\nThis is a friendly reminder to bring your snacks for computer club! Please plan to bring a box of snacks with your name on it and drop it off at SC4!\n\nRegards,\nComputer Club Officers";

      MailApp.sendEmail({ to: pemail, subject: subject, body: body });
      MailApp.sendEmail({ to: semail, subject: subject, body: body });
    }
  }
}

function FeesReminderWithConformation() {
  var response = Browser.msgBox(
    "Confirmation",
    "Are you sure you would like to send a fee reminder? This will email all members on both their school and personal email to pay their fees",
    Browser.Buttons.YES_NO
  );
  if (response == "yes") feesReminder();
}

function feesReminder() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var fees = ss.getSheetByName("Fees");

  var fnames = [];
  var lnames = [];
  var values = fees.getRange(2, 1, fees.getLastRow(), fees.getLastColumn()).getValues();

  for (var i = 0; i < values.length; i++) {
    if ((values[i][1]) == false) {
      var name = values[i][0].toString();
      var fname = name.substring(0, name.indexOf(" "));
      var lname = name.substring(name.indexOf(" ") + 1);
      fnames.push(fname);
      lnames.push(lname);
    }
  }

  var ifr = ss.getSheetByName("Initial Form Responses");
  var ifrvalues = ifr.getRange(2, 1, ifr.getLastRow() - 1, ifr.getLastColumn()).getValues();

  for (var k = 0; k < ifrvalues.length; k++) {
    if (
      (fnames.indexOf(ifrvalues[k][1]) != -1) &&
      (lnames.indexOf(ifrvalues[k][2]) != -1) &&
      (fnames.indexOf(ifrvalues[k][1]) == lnames.indexOf(ifrvalues[k][2]))
    ) {
      var pemail = ifrvalues[k][3].toString();
      var semail = ifrvalues[k][4].toString();
      var subject = "Fees Reminder";
      var body = "Dear " + ifrvalues[k][1].toString() + " " + ifrvalues[k][2].toString() +
        ",\n\nThis is a friendly reminder that your fees are due for computer club! Please plan to pay your $5.00 fee on OSP or write a check to Mrs. Norris!\n\nRegards,\nComputer Club Officers";

      MailApp.sendEmail({ to: pemail, subject: subject, body: body });
      MailApp.sendEmail({ to: semail, subject: subject, body: body });
    }
  }
}
