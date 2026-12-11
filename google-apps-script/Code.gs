function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const secret = PropertiesService.getScriptProperties()
    .getProperty("WEBHOOK_SECRET");

  if (data.secret !== secret) {
    return jsonResponse({ ok: false, error: "Unauthorized" });
  }

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("Appointments");

  if (!sheet) {
    return jsonResponse({ ok: false, error: "Appointments sheet not found" });
  }

  sheet.appendRow([
    new Date(),
    data.patient_name || "",
    data.phone || "",
    data.email || "",
    data.treatment_name || "",
    data.treatment_price_inr || "",
    data.appointment_date || "",
    data.appointment_time || "",
    data.booking_status || "requested",
    data.patient_notes || ""
  ]);

  return jsonResponse({ ok: true });
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
