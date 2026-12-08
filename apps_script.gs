/**
 * KoNet user study: receives one finished session (JSON, sent by index.html), appends it to the spreadsheet this
 * script is bound to, and mails a short summary to the account that deployed the script (no address is written here).
 * Sheet "sessions": one row per participant. Sheet "answers": one row per answered item.
 * Setup: see README.md ("수집 시트 만들기").
 */
const NOTIFY_BY_MAIL = true;   // false: only the spreadsheet
const SESSION_HEADER = ["received", "session", "version", "started", "finished", "native", "device", "mobile", "checks_passed", "checks", "answers"];
const ANSWER_HEADER = ["session", "n", "kind", "id", "slug", "rival", "order", "sync", "natural", "sync_ours", "natural_ours", "plays", "seconds", "check_pass"];
const RIVAL_NAMES = { latentsync: "LatentSync 1.5", ditto: "Ditto (공식)", videoretalking: "VideoReTalking", musetalk: "MuseTalk 1.5" };

function sheet_(name, header) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(name);
  if (!sheet) {
    sheet = book.insertSheet(name);
    sheet.appendRow(header);
  }
  return sheet;
}

function summary_(data) {
  const lines = [];
  for (const rival of Object.keys(RIVAL_NAMES)) {
    const own = (data.answers || []).filter(a => a.kind === "pair" && a.rival === rival);
    if (!own.length) continue;
    const better = own.filter(a => a.sync_ours > 0).length, same = own.filter(a => a.sync_ours === 0).length;
    lines.push(`  ${RIVAL_NAMES[rival]}: 입 모양이 우리 쪽이 낫다 ${better}, 비슷 ${same}, 상대가 낫다 ${own.length - better - same}`);
  }
  return lines.join("\n");
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let data;
  try {
    data = JSON.parse(e.postData.contents);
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
  } finally {
    lock.releaseLock();
  }
  try {
    updateSummary();
  } catch (error) {
    console.error(error);
  }
  if (NOTIFY_BY_MAIL) {
    const book = SpreadsheetApp.getActiveSpreadsheet();
    const total = book.getSheetByName("sessions").getLastRow() - 1;
    const body = [`참가 번호 ${data.session}`, `한국어 모국어: ${data.native}, 듣는 장치: ${data.device}`,
                  `주의력 확인 ${data.checks_passed}/${data.checks} 통과`, summary_(data), "",
                  `지금까지 ${total}명 참여. 전체 기록: ${book.getUrl()}`].join("\n");
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), `[KoNet 평가] 새 응답 (${total}명째)`, body);
  }
  return ContentService.createTextOutput("ok");
}

/**
 * Rebuilds the "요약" sheet: participants, attention checks, and for every rival and question the share of pairs where
 * our video was preferred / judged the same / the rival was preferred, from sessions that passed both checks.
 * Called after every answer (it can also be run by hand from the script editor).
 */
function updateSummary() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sessionSheet = book.getSheetByName("sessions"), answerSheet = book.getSheetByName("answers");
  if (!sessionSheet || !answerSheet) return;
  const sessions = sessionSheet.getDataRange().getValues().slice(1).filter(r => r[1] && String(r[2]) !== "test");
  const good = sessions.filter(r => Number(r[8]) === Number(r[9]) && Number(r[9]) > 0);
  const goodIds = new Set(good.map(r => r[1]));
  const answers = answerSheet.getDataRange().getValues().slice(1).filter(a => goodIds.has(a[0]) && a[2] === "pair");
  const width = 7, pad = row => row.concat(Array(width - row.length).fill(""));
  const rows = [pad(["KoNet 사용자 평가 요약"]), pad(["갱신", new Date()]), pad([]),
                pad(["참여자 (끝까지 마침)", sessions.length]),
                pad(["주의력 확인 모두 통과 (집계 대상)", good.length]),
                pad(["  그중 한국어 모국어", good.filter(r => r[5] === "yes").length]),
                pad(["  그중 이어폰·헤드폰", good.filter(r => r[6] === "headphones").length]), pad([]),
                ["질문", "상대 모델", "쌍 수", "우리가 낫다", "비슷함", "상대가 낫다", "평균 (−2~+2, +는 우리 쪽)"]];
  for (const [question, column] of [["입 모양과 소리", 9], ["자연스러움", 10]]) {
    for (const rival of Object.keys(RIVAL_NAMES)) {
      const values = answers.filter(a => a[5] === rival).map(a => Number(a[column]));
      const n = values.length;
      const share = test => n ? values.filter(test).length / n : "";
      rows.push([question, RIVAL_NAMES[rival], n, share(v => v > 0), share(v => v === 0), share(v => v < 0),
                 n ? values.reduce((x, y) => x + y, 0) / n : ""]);
    }
  }
  let sheet = book.getSheetByName("요약");
  if (!sheet) sheet = book.insertSheet("요약", 0);
  sheet.clear();
  sheet.getRange(1, 1, rows.length, width).setValues(rows);
  sheet.getRange(1, 1).setFontWeight("bold").setFontSize(13);
  sheet.getRange(9, 1, 1, width).setFontWeight("bold");
  sheet.getRange(10, 4, 8, 3).setNumberFormat("0.0%");
  sheet.getRange(10, 7, 8, 1).setNumberFormat("+0.00;-0.00;0.00");
  [260, 150, 70, 100, 80, 100, 190].forEach((pixels, i) => sheet.setColumnWidth(i + 1, pixels));
}

/** Two-sided 95% t value for df degrees of freedom (normal value from 61 on). */
function t95_(df) {
  const table = [12.706, 4.303, 3.182, 2.776, 2.571, 2.447, 2.365, 2.306, 2.262, 2.228, 2.201, 2.179, 2.160, 2.145, 2.131,
                 2.120, 2.110, 2.101, 2.093, 2.086, 2.080, 2.074, 2.069, 2.064, 2.060, 2.056, 2.052, 2.048, 2.045, 2.042];
  if (df <= 30) return table[df - 1];
  return df <= 60 ? 2.0 : 1.96;
}

/**
 * Totals only, for the challenge page (no session ids, no individual answers): participants, sessions that passed the
 * attention checks, and for every question and rival the share of pairs where ours / neither / the rival was preferred,
 * the mean (-2..+2, + = ours) and a 95% interval over participants (t interval of each participant's mean).
 */
function results_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sessionSheet = book.getSheetByName("sessions"), answerSheet = book.getSheetByName("answers");
  const out = { updated: new Date().toISOString(), participants: 0, passed: 0, native: 0, headphones: 0, rows: [] };
  if (!sessionSheet || !answerSheet) return out;
  const sessions = sessionSheet.getDataRange().getValues().slice(1).filter(r => r[1] && String(r[2]) !== "test");
  const good = sessions.filter(r => Number(r[8]) === Number(r[9]) && Number(r[9]) > 0);
  const goodIds = new Set(good.map(r => r[1]));
  const answers = answerSheet.getDataRange().getValues().slice(1).filter(a => goodIds.has(a[0]) && a[2] === "pair");
  out.participants = sessions.length;
  out.passed = good.length;
  out.native = good.filter(r => r[5] === "yes").length;
  out.headphones = good.filter(r => r[6] === "headphones").length;
  for (const [question, column] of [["sync", 9], ["natural", 10]]) {
    for (const rival of Object.keys(RIVAL_NAMES)) {
      const own = answers.filter(a => a[5] === rival);
      const values = own.map(a => Number(a[column]));
      const n = values.length;
      const byPerson = {};
      own.forEach((a, i) => (byPerson[a[0]] = byPerson[a[0]] || []).push(values[i]));
      const people = Object.values(byPerson).map(v => v.reduce((x, y) => x + y, 0) / v.length);
      const k = people.length;
      const mean = n ? values.reduce((x, y) => x + y, 0) / n : null;
      let low = null, high = null;
      if (k >= 2) {
        const m = people.reduce((x, y) => x + y, 0) / k;
        const sd = Math.sqrt(people.reduce((x, y) => x + (y - m) * (y - m), 0) / (k - 1));
        const half = t95_(k - 1) * sd / Math.sqrt(k);
        low = m - half;
        high = m + half;
      }
      out.rows.push({ question: question, rival: rival, name: RIVAL_NAMES[rival], pairs: n, people: k,
                      ours: n ? values.filter(v => v > 0).length / n : null, same: n ? values.filter(v => v === 0).length / n : null,
                      theirs: n ? values.filter(v => v < 0).length / n : null, mean: mean, low: low, high: high });
    }
  }
  return out;
}

function doGet(e) {
  if (e && e.parameter && e.parameter.summary) {
    return ContentService.createTextOutput(JSON.stringify(results_())).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput("KoNet user study collector is running.");
}

/** Run once from the editor after deploying: checks that the sheet and the mail work. */
function selfTest() {
  doPost({ postData: { contents: JSON.stringify({ session: "selftest-" + Date.now(), version: "test", started: "", finished: "",
    native: "yes", device: "headphones", mobile: false, checks_passed: 2, checks: 2,
    answers: [{ n: 1, kind: "pair", id: "c00-latentsync", slug: "test", rival: "latentsync", order: "ab", sync: -1, natural: 0,
                sync_ours: 1, natural_ours: 0, plays: 1, seconds: 12.3 }] }) } });
}
