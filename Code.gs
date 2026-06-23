function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const values = sheet.getDataRange().getValues();
  const rows = values.slice(1).map((r) => ({
    type: r[0],
    number: r[1],
    start: r[2],
    end: r[3],
    depart: r[4],
    note: r[5],
  }));
  return ContentService.createTextOutput(JSON.stringify(rows)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const data = e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
  const row = [
    data.type || "",
    data.number || "",
    data.start || "",
    data.end || "",
    data.depart || "",
    data.note || "",
  ];
  SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().appendRow(row);
  return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
}
