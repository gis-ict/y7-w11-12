/**
 * GIS Technologies homework and test receiver (version 3).
 *
 * 1. Every send is first copied to the "Raw log" tab, so nothing is ever lost.
 * 2. One row per submission goes to the tab named in data["Year"]
 *    (for example "Year 7", "Year 8 (W11)" or "Y7 Term 1 Test").
 * 3. A send that carries a "Submission ID" is only written once, so a student
 *    who presses Send twice, or a page that retries, never makes a duplicate.
 * 4. Tests that send "Out of" and "Weight %" get live columns:
 *    Teacher marks (you type these) -> Total -> Percent -> Weighted.
 * 5. Homework (not tests) keeps one line per student on the "Scores" tab.
 * 6. A script lock queues students who send at the same moment.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(60000); // queue up to 60 s when many students send together
  } catch (err) {
    return reply_({ ok: false, retry: true, error: "busy" });
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();
    const body = (e && e.postData && e.postData.contents) || "";
    let data;
    try {
      data = JSON.parse(body);
    } catch (err) {
      rawLog_(ss, now, "(unreadable)", "", body);
      return reply_({ ok: false, error: "bad data" });
    }
    const tab = String(data["Year"] || "Responses").trim();
    const sid = String(data["Submission ID"] || "").trim();
    rawLog_(ss, now, tab, sid, body);

    const sh = ss.getSheetByName(tab) || ss.insertSheet(tab);

    // Duplicate check: the same Submission ID is never written twice.
    if (sid && sh.getLastRow() > 1) {
      const hit = sh.createTextFinder(sid).matchEntireCell(true).findNext();
      if (hit && hit.getRow() > 1) return reply_({ ok: true, duplicate: true, id: sid });
    }

    const isTest = data["Out of"] !== undefined && data["Weight %"] !== undefined;
    const calc = isTest ? ["Teacher marks", "Total", "Percent", "Weighted"] : [];

    // Headers: keep existing order, add any new keys at the end.
    let headers = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    if (!headers.length || headers[0] !== "Received") headers = ["Received"].concat(headers.filter(String));
    const before = headers.length;
    Object.keys(data).forEach(k => {
      if (headers.indexOf(k) < 0) headers.push(k);
      // On a test, the four live columns sit right after "Auto marks".
      if (k === "Auto marks") calc.forEach(c => { if (headers.indexOf(c) < 0) headers.push(c); });
    });
    calc.forEach(c => { if (headers.indexOf(c) < 0) headers.push(c); });
    if (headers.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
    if (headers.length !== before || sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#f3e6e8");
      sh.setFrozenRows(1);
    }

    const row = sh.getLastRow() + 1;
    const values = headers.map(h => {
      if (h === "Received") return now;
      if (calc.indexOf(h) >= 0) return "";
      return clean_(data[h]);
    });
    sh.getRange(row, 1, 1, headers.length).setValues([values]);

    if (isTest) testFormulas_(sh, headers, row, data);
    else upsertScore_(ss, data, now);

    SpreadsheetApp.flush();
    return reply_({ ok: true, id: sid, row: row });
  } catch (err) {
    return reply_({ ok: false, retry: true, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** Live formulas so the weighted mark updates as soon as you type teacher marks. */
function testFormulas_(sh, headers, row, data) {
  const col = h => headers.indexOf(h) + 1;
  const A = h => columnLetter_(col(h)) + row;
  const outOf = Number(data["Out of"]) || 0;
  const weight = Number(String(data["Weight %"]).replace("%", "")) || 0;
  sh.getRange(row, col("Auto marks")).setValue(Number(data["Auto marks"]) || 0);
  sh.getRange(row, col("Out of")).setValue(outOf);
  sh.getRange(row, col("Weight %")).setValue(weight);
  sh.getRange(row, col("Total")).setFormula("=N(" + A("Auto marks") + ")+N(" + A("Teacher marks") + ")");
  sh.getRange(row, col("Percent")).setFormula("=IF(N(" + A("Out of") + ")=0,\"\"," + A("Total") + "/" + A("Out of") + ")").setNumberFormat("0%");
  sh.getRange(row, col("Weighted")).setFormula("=IF(N(" + A("Out of") + ")=0,\"\",ROUND(" + A("Total") + "/" + A("Out of") + "*" + A("Weight %") + ",2))").setNumberFormat("0.00");
  sh.getRange(row, col("Teacher marks")).setBackground("#fff7d6");
}

function columnLetter_(n) {
  let s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/** Safety net: every send is stored as received, before anything else happens. */
function rawLog_(ss, when, tab, sid, body) {
  const sh = ss.getSheetByName("Raw log") || ss.insertSheet("Raw log");
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 4).setValues([["Received", "Tab", "Submission ID", "Data"]]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  sh.appendRow([when, tab, sid, String(body).slice(0, 49000)]);
}

function reply_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v) {
  v = v === undefined || v === null ? "" : String(v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function upsertScore_(ss, data, when) {
  const H = ["Year", "Name", "Class", "Score", "Out of", "Percent", "Last sent", "Times sent"];
  const sc = ss.getSheetByName("Scores") || ss.insertSheet("Scores", 0);
  if (sc.getLastRow() === 0) {
    sc.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight("bold").setBackground("#7a1f2b").setFontColor("#ffffff");
    sc.setFrozenRows(1);
    sc.getRange("F:F").setNumberFormat("0%");
    sc.getRange("G:G").setNumberFormat("d mmm yyyy, hh:mm");
  }
  const m = String(data["Total stars"] || "").match(/(\d+)\s*\/\s*(\d+)/);
  const score = m ? Number(m[1]) : "", outOf = m ? Number(m[2]) : "";
  const pct = m && outOf ? score / outOf : "";
  const key = (y, n) => String(y).trim().toLowerCase() + "|" + String(n).trim().toLowerCase();
  const me = key(data["Year"], data["Name"]);
  const rows = sc.getLastRow() > 1 ? sc.getRange(2, 1, sc.getLastRow() - 1, H.length).getValues() : [];
  const i = rows.findIndex(r => key(r[0], r[1]) === me);
  const times = i >= 0 ? Number(rows[i][7] || 1) + 1 : 1;
  const line = [clean_(data["Year"]), clean_(data["Name"]), clean_(data["Class"]), score, outOf, pct, when, times];
  if (i >= 0) sc.getRange(i + 2, 1, 1, H.length).setValues([line]);
  else sc.appendRow(line);
}

/** Run once by hand: fills the Scores tab from the sends already in the year tabs. */
function buildScoresFromExisting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ["Year 6", "Year 7", "Year 8", "Year 8 (W11)"].forEach(t => {
    const sh = ss.getSheetByName(t);
    if (!sh || sh.getLastRow() < 2) return;
    const v = sh.getDataRange().getValues(), h = v[0];
    v.slice(1).forEach(r => {
      const d = {}; h.forEach((k, j) => d[k] = r[j]);
      if (d["Name"]) upsertScore_(ss, d, d["Received"] || new Date());
    });
  });
}
