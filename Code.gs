const SPREADSHEET_ID = "1UXNXKf3lEq0uZdeyW7o9_gKvrZui9nP0396A08as9Bk";
const REQUIRED_HEADERS = ["Station Code", "Issue", "Issue Type", "Date", "Status"];

function doGet(e) {
  const callback = (e && e.parameter && e.parameter.callback) || "";
  const action = (e && e.parameter && e.parameter.action) || "list";
  let result;
  try {
    if (action !== "list") throw new Error("Unsupported action");
    result = { ok: true, issues: getIssues_() };
  } catch (err) {
    result = { ok: false, error: String(err.message || err) };
  }
  const json = JSON.stringify(result);
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + "(" + json + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.action === "create") createIssue_(p);
    else if (p.action === "solve") solveIssue_(p.id);
    else throw new Error("Unsupported action");
    return HtmlService.createHtmlOutput("OK");
  } catch (err) {
    return HtmlService.createHtmlOutput("ERROR: " + escapeHtml_(String(err.message || err)));
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheets()[0];
  if (!sheet) throw new Error("No worksheet tab found.");
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const firstRow = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  if (!firstRow.some(String)) {
    sheet.getRange(1, 1, 1, REQUIRED_HEADERS.length).setValues([REQUIRED_HEADERS]);
  } else {
    const normalized = firstRow.map(normalizeHeader_);
    REQUIRED_HEADERS.forEach(h => {
      if (!normalized.includes(normalizeHeader_(h))) {
        const col = sheet.getLastColumn() + 1;
        sheet.getRange(1, col).setValue(h);
        normalized.push(normalizeHeader_(h));
      }
    });
  }
  return sheet;
}

function normalizeHeader_(value) {
  return String(value || "").trim().toLowerCase().replace(/[^a-z0-9]/g, "");
}

function getIssues_() {
  const sh = getSheet_();
  const values = sh.getDataRange().getValues();
  const display = sh.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const headers = display[0].map(normalizeHeader_);
  const col = name => headers.indexOf(normalizeHeader_(name));
  const c = {
    station: col("Station Code"), issue: col("Issue"), type: col("Issue Type"),
    date: col("Date"), status: col("Status")
  };
  return values.slice(1).map((r, i) => ({
    id: String(i + 2),
    stationCode: c.station >= 0 ? String(r[c.station] ?? "") : "",
    issue: c.issue >= 0 ? String(r[c.issue] ?? "") : "",
    issueType: c.type >= 0 ? String(r[c.type] ?? "") : "",
    date: c.date >= 0 ? display[i + 1][c.date] : "",
    status: c.status >= 0 ? String(r[c.status] || "PENDING").toUpperCase() : "PENDING"
  })).filter(x => x.stationCode || x.issue || x.issueType);
}

function createIssue_(p) {
  const station = String(p.stationCode || "").trim();
  const issue = String(p.issue || "").trim();
  const type = String(p.issueType || "").trim();
  const date = String(p.date || "").trim();
  if (!station || !issue || !type || !date) {
    throw new Error("Station Code, Issue, Issue Type and Date are required.");
  }
  if (station.length > 40 || issue.length > 1500) throw new Error("Input is too long.");
  const sh = getSheet_();
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(normalizeHeader_);
  const row = new Array(sh.getLastColumn()).fill("");
  const put = (name, value) => {
    const idx = headers.indexOf(normalizeHeader_(name));
    if (idx >= 0) row[idx] = value;
  };
  put("S.no", Math.max(1, sh.getLastRow()));
  put("Station Code", station);
  put("Issue", issue);
  put("Issue Type", type);
  put("Date", date);
  put("Status", "PENDING");
  sh.appendRow(row);
}

function solveIssue_(id) {
  const row = Number(id);
  const sh = getSheet_();
  if (!Number.isInteger(row) || row < 2 || row > sh.getLastRow()) throw new Error("Invalid issue reference.");
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(normalizeHeader_);
  const statusCol = headers.indexOf(normalizeHeader_("Status")) + 1;
  if (statusCol < 1) throw new Error("Status column not found.");
  sh.getRange(row, statusCol).setValue("SOLVED");
}

function escapeHtml_(s) {
  return s.replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
