// Google Apps Script - penyimpanan Jadwal & Agenda di Google Sheets
// Sheet "Jadwal" dan "Agenda" dibuat otomatis di spreadsheet ini.

const HEADERS = ["id", "tanggal", "jenis", "tempat", "tema", "status", "mulai", "berakhir", "nama"];

function doGet() {
  return json({ jadwal: readAll("Jadwal"), agenda: readAll("Agenda") });
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const name = body.sheet === "agenda" ? "Agenda" : "Jadwal";
  replaceAll(name, body.items || []);
  return json({ ok: true });
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function readAll(name) {
  const sh = getSheet(name);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1)
    .filter(row => String(row[0]).trim() !== "")
    .map(row => {
      const item = {};
      headers.forEach((h, i) => { if (h) item[h] = toText(row[i], h); });
      return item;
    });
}

function toText(v, header) {
  if (v instanceof Date) {
    const fmt = header === "tanggal" ? "yyyy-MM-dd" : "yyyy-MM-dd'T'HH:mm";
    return Utilities.formatDate(v, "Asia/Jakarta", fmt);
  }
  return String(v);
}

// Menulis ulang seluruh isi sheet dengan data terbaru dari aplikasi
function replaceAll(name, items) {
  const sh = getSheet(name);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, HEADERS.length).clearContent();
  if (items.length === 0) return;
  const rows = items.map(it =>
    HEADERS.map(h => (it[h] !== undefined && it[h] !== null) ? String(it[h]) : "")
  );
  sh.getRange(2, 1, rows.length, HEADERS.length).setNumberFormat("@").setValues(rows);
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
