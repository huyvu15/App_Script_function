function sendThankYouEmails() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sheet"); 
  var data = sheet.getRange("A2:A" + sheet.getLastRow()).getValues();

  for (var i = 0; i < data.length; i++) {
    var email = data[i][0];
    if (email && email.toString().trim() !== "") {
      MailApp.sendEmail({
        to: email,
        subject: "Cảm ơn bạn đã đăng ký blog",
        body: "Chào bạn,\n\nCảm ơn bạn đã đăng ký blog của mình. Chúc bạn một ngày tốt lành!\n\nTrân trọng."
      });
    }
  }
}