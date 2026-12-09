/**
 * Paste this into Extensions > Apps Script for the Google Sheet
 * that should collect AP Almira Clan Member Information submissions.
 * Then Deploy > New deployment > Web app > Execute as "Me",
 * Who has access "Anyone" — and use the resulting /exec URL
 * as scriptURL in p6sample.html / p6fromdocs.html / P6_RECORDS.html.
 *
 * After editing this file, open the Apps Script project behind the
 * sheet, paste the full contents over the existing code, then
 * Deploy > Manage deployments > edit the existing deployment > New
 * version, so the /exec URL already used by the site starts serving
 * doGet too.
 */
function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var values = sheet.getDataRange().getValues();

  if (values.length === 0) {
    return ContentService
      .createTextOutput(JSON.stringify({ headers: [], rows: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var headers = values[0];
  var rows = values.slice(1).map(function (record) {
    var row = {};
    headers.forEach(function (header, i) {
      var cell = record[i];
      row[header] = (cell instanceof Date) ? cell.toISOString() : cell;
    });
    return row;
  });

  return ContentService
    .createTextOutput(JSON.stringify({ headers: headers, rows: rows }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  var headers = [
    "Timestamp",
    "Reference No.",
    "Full Name",
    "Nickname",
    "Sex",
    "Gender Identity",
    "Birthday",
    "Siblings Total",
    "Birth Order",
    "Education",
    "Contact Info",
    "Address",
    "Family Origin",
    "Mother Full Name",
    "Mother Nickname",
    "Father Full Name",
    "Father Nickname"
  ];

  // Write the header row once, if the sheet is still empty.
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }

  var p = e.parameter;
  var row = [
    new Date(),
    p["Reference No."] || "",
    p["Full Name"] || "",
    p["Nickname"] || "",
    p["Sex"] || "",
    p["Gender Identity"] || "",
    p["Birthday"] || "",
    p["Siblings Total"] || "",
    p["Birth Order"] || "",
    p["Education"] || "",
    p["Contact Info"] || "",
    p["Address"] || "",
    p["Family Origin"] || "",
    p["Mother Full Name"] || "",
    p["Mother Nickname"] || "",
    p["Father Full Name"] || "",
    p["Father Nickname"] || ""
  ];

  sheet.appendRow(row);

  return ContentService
    .createTextOutput(JSON.stringify({ result: "success" }))
    .setMimeType(ContentService.MimeType.JSON);
}
