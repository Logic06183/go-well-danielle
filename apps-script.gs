/**
 * Backend for Danielle's send-off page.
 * Paste into a Google Sheet: Extensions > Apps Script. Then Deploy > New deployment >
 * Web app, Execute as: Me, Who has access: Anyone. Copy the web app URL into index.html.
 * To hide a message, type TRUE in its Hidden column.
 */
const SHEET_NAME = "Messages";
const FOLDER_NAME = "Danielle send-off photos";

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["Timestamp", "Name", "Message", "Photo URL", "Hidden"]);
  }
  return sh;
}

function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

// Stop text being read as a spreadsheet formula
function plain_(s) {
  s = String(s || "").trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const entries = rows
    .filter(r => r[1] && String(r[4]).toUpperCase() !== "TRUE")
    .map(r => ({ name: String(r[1]), message: String(r[2]), photo: String(r[3] || "") }));
  return json_({ ok: true, entries: entries });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse((e.postData && e.postData.contents) || "{}");
    if (d.website) return json_({ ok: true }); // spam trap
    const name = plain_(d.name).slice(0, 60);
    const message = plain_(d.message).slice(0, 1500);
    if (!name || !message) return json_({ ok: false, error: "Add your name and a message to post." });

    let photo = "";
    const m = String(d.photo || "").match(/^data:image\/(jpeg|png|webp);base64,(.+)$/);
    if (m) {
      const bytes = Utilities.base64Decode(m[2]);
      if (bytes.length > 5 * 1024 * 1024) return json_({ ok: false, error: "That photo is too big. Try a smaller one." });
      const file = folder_().createFile(Utilities.newBlob(bytes, "image/" + m[1], "photo-" + Date.now() + "." + m[1]));
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photo = "https://lh3.googleusercontent.com/d/" + file.getId();
    }
    sheet_().appendRow([new Date(), name, message, photo, false]);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

// Run once from the editor to set up the tab and folder and approve access
function setup() {
  sheet_();
  folder_();
}
