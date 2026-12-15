const SHEET_NAME = "Murgueros";

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Nombre", "Apellido", "Fecha"]);
  }

  return sheet;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  try {
    const sheet = getOrCreateSheet();
    const values = sheet.getDataRange().getDisplayValues();
    const murgueros = [];

    for (let i = 1; i < values.length; i++) {
      const [nombre, apellido, fecha] = values[i];
      if (nombre || apellido) {
        murgueros.push({ nombre, apellido, fecha });
      }
    }

    return jsonResponse({ ok: true, murgueros });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const body = e.postData && e.postData.contents
      ? JSON.parse(e.postData.contents)
      : {};

    const nombre = String(body.nombre || "").trim();
    const apellido = String(body.apellido || "").trim();

    if (!nombre || !apellido) {
      return jsonResponse({ ok: false, error: "Nombre y apellido son obligatorios." });
    }

    const sheet = getOrCreateSheet();
    const fecha = Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      "dd/MM/yyyy HH:mm"
    );

    sheet.appendRow([nombre, apellido, fecha]);

    return jsonResponse({
      ok: true,
      murguero: { nombre, apellido, fecha }
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
