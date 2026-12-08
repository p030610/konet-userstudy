/**
 * KoNet user study: receives one finished session (JSON, sent by index.html) and appends it to the spreadsheet
 * this script is bound to. Sheet "sessions": one row per participant. Sheet "answers": one row per answered item.
 * Setup: see README.md ("수집 시트 만들기").
 */
const SESSION_HEADER = ["received", "session", "version", "started", "finished", "native", "device", "mobile", "checks_passed", "checks", "answers"];
const ANSWER_HEADER = ["session", "n", "kind", "id", "slug", "rival", "order", "sync", "natural", "sync_ours", "natural_ours", "plays", "seconds", "check_pass"];

function sheet_(name, header) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(name);
  if (!sheet) {
    sheet = book.insertSheet(name);
    sheet.appendRow(header);
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const sessions = sheet_("sessions", SESSION_HEADER);
    const answers = sheet_("answers", ANSWER_HEADER);
    const seen = sessions.getRange(1, 2, Math.max(sessions.getLastRow(), 1), 1).getValues().flat();
    if (seen.indexOf(data.session) !== -1) {
      return ContentService.createTextOutput("duplicate");
    }
    sessions.appendRow([new Date(), data.session, data.version, data.started, data.finished, data.native, data.device,
                        data.mobile, data.checks_passed, data.checks, (data.answers || []).length]);
    const rows = (data.answers || []).map(a => [data.session, a.n, a.kind, a.id, a.slug, a.rival, a.order, a.sync, a.natural,
                                               a.sync_ours, a.natural_ours, a.plays, a.seconds, a.check_pass === undefined ? "" : a.check_pass]);
    if (rows.length) {
      answers.getRange(answers.getLastRow() + 1, 1, rows.length, ANSWER_HEADER.length).setValues(rows);
    }
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput("KoNet user study collector is running.");
}
