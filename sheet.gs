// paste into the google sheet: extensions > apps script, then deploy as a web app
// (execute as: me, who has access: anyone)

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    sh.appendRow([new Date(), d.task, d.annotator, d.item, JSON.stringify(d.answers || {}), d.note || "", d.t || ""]);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput("ok");
}

// latest answers of one person on one task, so they can continue on another device
function doGet(e) {
  const task = e.parameter.task, name = e.parameter.name, out = {};
  const rows = sheet_().getDataRange().getValues().slice(1);
  // counts=1: how many other people have labeled each item, so each item gets two labelers
  if (e.parameter.counts) {
    const me = String(name).trim().toLowerCase(), seen = {};
    for (const r of rows) {
      const who = String(r[2]).trim().toLowerCase();
      if (r[1] !== task || who === me) continue;
      (seen[r[3]] = seen[r[3]] || {})[who] = 1;
    }
    for (const k in seen) out[k] = Object.keys(seen[k]).length;
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }
  for (const r of rows) {
    if (r[1] !== task || r[2] !== name) continue;
    if (!out[r[3]] || String(r[6]) > out[r[3]].t) out[r[3]] = {answers: JSON.parse(r[4] || "{}"), note: r[5], t: String(r[6])};
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("labels");
  if (!sh) {
    sh = ss.insertSheet("labels");
    sh.appendRow(["received", "task", "annotator", "item", "answers", "note", "time"]);
  }
  return sh;
}
