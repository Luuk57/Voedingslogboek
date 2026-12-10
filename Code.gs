const SHEET_NAME = "Invoer";
const NEVO_SHEET_NAME = "NEVO";
const START_ROW = 5; // Rij 4 bevat de kolomkoppen; data begint op rij 5

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || "list";
  if (action === "list") {
    return jsonResponse(getEntries());
  }
  if (action === "nevo") {
    return jsonResponse(getNevoList());
  }
  if (action === "init") {
    return jsonResponse({
      status: "success",
      entries: getEntries().entries || [],
      nevo: getNevoList().items || []
    });
  }
  return jsonResponse({ status: "ok", message: "Voedingsdagboek API actief" });
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);
    const action = payload.action || "add";

    if (action === "add") {
      return jsonResponse(addEntry(payload));
    }
    if (action === "update") {
      return jsonResponse(updateEntry(payload));
    }
    if (action === "delete") {
      return jsonResponse(deleteEntry(payload));
    }
    if (action === "add_nevo") {
      return jsonResponse(addNevoItem(payload));
    }

    return jsonResponse({ status: "error", message: "Onbekende actie: " + action });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

function formatCleanDate(val, tz) {
  if (!val) return "";
  if (val instanceof Date && !isNaN(val)) {
    return Utilities.formatDate(val, tz, "yyyy-MM-dd");
  }
  const s = String(val).trim();
  const isoMatch = s.match(/^(\d{4}-\d{2}-\d{2})/);
  if (isoMatch) return isoMatch[1];

  // Verwijder eventuele voorloop-weekdag zoals "Thu " of "Sat "
  const withoutWeekday = s.replace(/^(Mon|Tue|Wed|Thu|Fri|Sat|Sun|Ma|Di|Wo|Do|Vr|Za|Zo)\s+/i, "").trim();
  const parsed = new Date(withoutWeekday);
  if (!isNaN(parsed)) {
    return Utilities.formatDate(parsed, tz, "yyyy-MM-dd");
  }
  return withoutWeekday.slice(0, 10);
}

function formatCleanTime(val, tz) {
  if (!val) return "";
  if (val instanceof Date && !isNaN(val)) {
    return Utilities.formatDate(val, tz, "HH:mm");
  }
  const s = String(val).trim();
  const hhmmMatch = s.match(/^(\d{1,2}):(\d{2})/);
  if (hhmmMatch) {
    return hhmmMatch[1].padStart(2, "0") + ":" + hhmmMatch[2];
  }
  // Als er een tekststring zoals "Sat Dec 10 2026 08:40:00..." staat, haal tijdstip eruit
  const timeInStr = s.match(/(\d{1,2}):(\d{2})(?::\d{2})?/);
  if (timeInStr) {
    return timeInStr[1].padStart(2, "0") + ":" + timeInStr[2];
  }
  return "";
}

function getNevoList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(NEVO_SHEET_NAME);
  if (!sheet) {
    return { status: "success", items: [] };
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { status: "success", items: [] };
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  const items = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[0]) continue;
    items.push({
      naam: String(row[0]).trim(),
      categorie: String(row[1] || "").trim(),
      kalium: Number(row[2]) || 0,
      fosfaat: Number(row[3]) || 0,
      natrium: Number(row[4]) || 0,
      eiwitten: Number(row[5]) || 0,
      bron: String(row[6] || "NEVO (RIVM)").trim()
    });
  }

  return { status: "success", items: items };
}

function addNevoItem(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(NEVO_SHEET_NAME);
  if (!sheet) {
    return { status: "error", message: "Tabblad 'NEVO' niet gevonden." };
  }

  const nextRow = Math.max(sheet.getLastRow(), 1) + 1;
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    data.naam || "",
    data.categorie || "Eigen toevoeging",
    Number(data.kalium) || 0,
    Number(data.fosfaat) || 0,
    Number(data.natrium) || 0,
    Number(data.eiwitten) || 0,
    data.bron || "Eigen NEVO-invoer"
  ]]);

  return { status: "success", rowNumber: nextRow };
}

function getEntries() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    return { status: "error", message: "Tabblad 'Invoer' niet gevonden." };
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < START_ROW) {
    return { status: "success", entries: [] };
  }

  const numRows = lastRow - START_ROW + 1;
  const values = sheet.getRange(START_ROW, 1, numRows, 9).getValues();
  const tz = Session.getScriptTimeZone() || "Europe/Amsterdam";

  const entries = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const sheetRow = START_ROW + i;
    const isEmpty = row.every(cell => cell === "" || cell === null);
    if (isEmpty) continue;

    entries.push({
      rowNumber: sheetRow,
      datum: formatCleanDate(row[0], tz),
      tijdstip: formatCleanTime(row[1], tz),
      voedingsmiddel: row[2] || "",
      hoeveelheid: Number(row[3]) || 0,
      kalium: Number(row[4]) || 0,
      fosfaat: Number(row[5]) || 0,
      natrium: Number(row[6]) || 0,
      eiwitten: Number(row[7]) || 0,
      bron: row[8] || ""
    });
  }

  return { status: "success", entries: entries };
}

function addEntry(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);

  const lastRow = Math.max(sheet.getLastRow(), START_ROW - 1);
  const nextRow = lastRow + 1;

  sheet.getRange(nextRow, 1, 1, 9).setValues([[
    data.datum || "",
    data.tijdstip || "",
    data.voedingsmiddel || "",
    Number(data.hoeveelheid) || 0,
    Number(data.kalium) || 0,
    Number(data.fosfaat) || 0,
    Number(data.natrium) || 0,
    Number(data.eiwitten) || 0,
    data.bron || "PWA Invoer"
  ]]);

  ensureDateInDagtotalen(ss, data.datum);
  return { status: "success", rowNumber: nextRow };
}

function updateEntry(data) {
  const rowNumber = Number(data.rowNumber);
  if (!rowNumber || rowNumber < START_ROW) {
    return { status: "error", message: "Ongeldig rijnummer." };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);

  sheet.getRange(rowNumber, 1, 1, 9).setValues([[
    data.datum || "",
    data.tijdstip || "",
    data.voedingsmiddel || "",
    Number(data.hoeveelheid) || 0,
    Number(data.kalium) || 0,
    Number(data.fosfaat) || 0,
    Number(data.natrium) || 0,
    Number(data.eiwitten) || 0,
    data.bron || ""
  ]]);

  ensureDateInDagtotalen(ss, data.datum);
  return { status: "success", rowNumber: rowNumber };
}

function deleteEntry(data) {
  const rowNumber = Number(data.rowNumber);
  if (!rowNumber || rowNumber < START_ROW) {
    return { status: "error", message: "Ongeldig rijnummer." };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  sheet.deleteRow(rowNumber);

  return { status: "success", deletedRow: rowNumber };
}

function ensureDateInDagtotalen(ss, datum) {
  if (!datum) return;
  const totaalSheet = ss.getSheetByName("Dagtotalen");
  if (!totaalSheet) return;

  const tz = Session.getScriptTimeZone() || "Europe/Amsterdam";
  const datums = totaalSheet.getRange("A5:A100").getValues().flat();
  const bestaat = datums.some(d => {
    if (!d) return false;
    return formatCleanDate(d, tz) === datum;
  });

  if (!bestaat) {
    const legeIndex = datums.findIndex(d => d === "" || d === null);
    if (legeIndex !== -1) {
      totaalSheet.getRange(legeIndex + 5, 1).setValue(datum);
    }
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
