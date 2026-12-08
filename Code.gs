function doGet(e) {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Vitaal & Helder")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function saveMealToSheet(payload) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Tijdstip", "Maaltijd", "Calorieën"]);
  }

  var naam = (payload && payload.naam ? payload.naam : "").toString().trim();
  var calorieen = Number(payload && payload.calorieen);

  if (!naam) {
    return { status: "error", message: "De naam van de maaltijd ontbreekt." };
  }

  if (isNaN(calorieen) || calorieen <= 0) {
    return { status: "error", message: "Het aantal calorieën moet groter zijn dan 0." };
  }

  var netCalorieen = Math.round(calorieen);
  sheet.appendRow([new Date(), naam, netCalorieen]);

  return {
    status: "success",
    message: "Opgeslagen in Google Sheets.",
    maaltijd: naam,
    calorieen: netCalorieen
  };
}

function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    var data = JSON.parse(raw);
    var result = saveMealToSheet(data);

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({
        status: "error",
        message: "Fout bij opslaan: " + err.toString()
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
