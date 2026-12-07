/**
 * Internship attendance backend.
 * Receives the form data, saves the work image in a Drive folder,
 * and adds one row to the attendance Google Sheet.
 */

// ====== EDIT THESE ======
const SHEET_ID  = "1d-SsW46lnnHk8MaBYXVmNP4PP1iHhqbHD0UM7oRoEl8";   // from the sheet URL: /d/<THIS PART>/edit
const FOLDER_ID = "1bf3Y3UEZKigV4GyDl_SuicQplcv3BxAW";   // from the folder URL: /folders/<THIS PART>
const SHEET_TAB = "Attendance";
const ACCESS_CODE = "";                            // optional, e.g. "intern2026". Leave "" for none.
// ========================

const HEADERS = ["Timestamp", "Name", "Date", "In-time", "Out-time",
                 "Daily hours", "Work description", "Work image link"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);

    if (ACCESS_CODE && d.code !== ACCESS_CODE) throw new Error("Wrong access code");
    if (!d.name || !d.date || !d.inTime || !d.outTime) throw new Error("Missing fields");

    // Recalculate hours on the server so the sheet is always correct
    const mins = toMin(d.outTime) - toMin(d.inTime);
    if (mins <= 0) throw new Error("Out-time must be after in-time");
    const hours = Math.round(mins / 60 * 100) / 100;

    // Save image
    let link = "";
    if (d.image) {
      const safeName = String(d.name).replace(/[^\w\- ]/g, "").replace(/\s+/g, "_");
      const blob = Utilities.newBlob(Utilities.base64Decode(d.image),
                                     d.imageType || "image/jpeg",
                                     safeName + "_" + d.date + ".jpg");
      const file = getStudentFolder(safeName).createFile(blob);
      link = file.getUrl();
    }

function getStudentFolder(name) {
  const parent = DriveApp.getFolderById(FOLDER_ID);
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
    // Append row
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sh = ss.getSheetByName(SHEET_TAB) || ss.insertSheet(SHEET_TAB);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
      sh.setFrozenRows(1);
    }
    sh.appendRow([new Date(), d.name, d.date, d.inTime, d.outTime, hours,
                  d.description, link]);

    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json({ ok: true, message: "Attendance service is running" }); }

function toMin(t) { const p = t.split(":"); return Number(p[0]) * 60 + Number(p[1]); }

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
