// Google Apps Script for the RSVP sheet.
// Paste into Extensions → Apps Script of a new Google Sheet, then Deploy → New deployment → Web app
// (Execute as: Me, Who has access: Anyone). Copy the Web app URL into wedding.json → rsvpEndpoint.

const KEY = "rami-lina-2027"; // must match wedding.json → dashboardKey
const HEAD = ["time", "name", "coming", "guests", "note", "lang"];

function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(HEAD);
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Guest sends a reply.
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name || "").trim().slice(0, 80);
    const coming = d.coming === "yes" ? "yes" : "no";
    const guests = coming === "yes" ? Math.max(1, Math.min(4, Number(d.guests) || 1)) : 0;
    const note = String(d.note || "").trim().slice(0, 300);
    const lang = d.lang === "en" ? "en" : "ar";
    if (!name) return json_({ ok: false, error: "name" });
    sheet_().appendRow([new Date(), name, coming, guests, note, lang]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// Couple reads the replies (dashboard.html?key=...).
function doGet(e) {
  if ((e.parameter.key || "") !== KEY) return json_({ ok: false, error: "key" });
  const rows = sheet_().getDataRange().getValues().slice(1);
  return json_({
    ok: true,
    rows: rows.map(r => ({ time: r[0], name: r[1], coming: r[2], guests: r[3], note: r[4], lang: r[5] })),
  });
}
