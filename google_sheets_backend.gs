// =====================================================
// CAREER STABILITY ASSESSMENT — APPS SCRIPT BACKEND
// =====================================================
// SETUP INSTRUCTIONS:
// 1. Open your Google Sheet
// 2. Extensions > Apps Script
// 3. Replace all existing code with this file
// 4. Change ADMIN_TOKEN below to something private
// 5. Click Deploy > New Deployment
//    - Type: Web App
//    - Execute as: Me
//    - Who has access: Anyone
// 6. Copy the Web App URL
// 7. Paste it as SUBMISSION_ENDPOINT in both index.html and admin.html
// =====================================================

var ADMIN_TOKEN = "vishal-admin-2025-private"; // CHANGE THIS

// ---- Column headers ----
function getHeaders() {
  var h = [
    "Submission ID", "Submitted At", "Name", "Email", "Role",
    "Industry", "Experience", "Age Band", "Country", "Biggest Fear",
    "Total Score", "Risk Category", "Dominant Pattern", "Raw JSON"
  ];
  for (var i = 1; i <= 25; i++) h.push("Q" + i);
  return h;
}

function ensureSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Responses");
  if (!sheet) {
    sheet = ss.insertSheet("Responses");
    sheet.appendRow(getHeaders());
    sheet.setFrozenRows(1);
    // Style header row
    var headerRange = sheet.getRange(1, 1, 1, getHeaders().length);
    headerRange.setBackground("#1d3a2f");
    headerRange.setFontColor("#ffffff");
    headerRange.setFontWeight("bold");
  }
  // Ensure headers exist if sheet was pre-existing
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(getHeaders());
  }
  return sheet;
}

// =====================================================
// POST: Receive form submissions
// =====================================================
function doPost(e) {
  var output = ContentService.createTextOutput();
  output.setMimeType(ContentService.MimeType.JSON);

  try {
    var payload = {};
    try {
      payload = JSON.parse(e.postData.contents || "{}");
    } catch (err) {
      payload = e.parameter || {};
    }

    var sheet = ensureSheet();
    var headers = getHeaders();

    var profile = payload.profile || {};
    var answers = payload.answers || {};
    var risk = payload.riskCat || payload.rc || {};
    var pattern = payload.pattern || payload.pat || {};

    var rowObj = {
      "Submission ID":   payload.submissionId || "",
      "Submitted At":    payload.submittedAt || new Date().toISOString(),
      "Name":            profile.name || "",
      "Email":           profile.email || "",
      "Role":            profile.role || "",
      "Industry":        profile.industry || "",
      "Experience":      profile.exp || "",
      "Age Band":        profile.age || "",
      "Country":         profile.country || "",
      "Biggest Fear":    profile.fear || "",
      "Total Score":     payload.total || "",
      "Risk Category":   risk.label || risk.lbl || "",
      "Dominant Pattern":pattern.name || pattern.n || "",
      "Raw JSON":        JSON.stringify(payload)
    };

    for (var q = 1; q <= 25; q++) {
      rowObj["Q" + q] = answers["q" + q] || "";
    }

    var row = headers.map(function(h) { return rowObj[h] !== undefined ? rowObj[h] : ""; });
    sheet.appendRow(row);

    output.setContent(JSON.stringify({ ok: true, submissionId: payload.submissionId || "" }));
  } catch (err) {
    output.setContent(JSON.stringify({ ok: false, error: err.message }));
  }

  // CRITICAL: return with CORS headers
  return output;
}

// =====================================================
// GET: List responses (admin) OR handle ping fallback
// =====================================================
function doGet(e) {
  var params = e.parameter || {};
  var callback = params.callback || "cb";

  // ---- Ping fallback from image pixel (stores minimal data) ----
  if (params.action === "ping") {
    try {
      var sheet = ensureSheet();
      // Store a minimal row for the ping — full data comes via POST
      // This is a safety net only; don't rely on it for full data
      var row = new Array(getHeaders().length).fill("");
      row[0] = params.id || "";
      row[1] = new Date().toISOString();
      row[2] = params.name || "";
      row[3] = params.email || "";
      row[10] = params.score || "";
      row[11] = params.risk || "";
      row[12] = params.pattern || "";
      row[13] = "[PING FALLBACK — PARTIAL DATA]";
      // Only append if no existing row with this ID
      var data = sheet.getDataRange().getValues();
      var exists = data.some(function(r) { return r[0] === (params.id || ""); });
      if (!exists && params.id) sheet.appendRow(row);
    } catch(err) {}
    return ContentService
      .createTextOutput(callback + "({ok:true})")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  // ---- Admin: list responses ----
  if (params.action !== "list") {
    return ContentService
      .createTextOutput(callback + "(" + JSON.stringify({ ok: false, error: "Unknown action" }) + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  if (!params.token || params.token !== ADMIN_TOKEN) {
    return ContentService
      .createTextOutput(callback + "(" + JSON.stringify({ ok: false, error: "Unauthorized" }) + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  try {
    var sheet = ensureSheet();
    if (sheet.getLastRow() < 2) {
      return ContentService
        .createTextOutput(callback + "(" + JSON.stringify({ ok: true, rows: [] }) + ")")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }

    var values = sheet.getDataRange().getValues();
    var headers = values[0];

    function col(row, name) {
      var idx = headers.indexOf(name);
      return idx >= 0 ? String(row[idx] || "") : "";
    }

    var rows = [];
    for (var i = 1; i < values.length; i++) {
      var row = values[i];
      if (!col(row, "Name") && !col(row, "Email")) continue; // skip empty rows
      var item = {
        rowNumber:      i + 1,
        submissionId:   col(row, "Submission ID"),
        submittedAt:    col(row, "Submitted At"),
        name:           col(row, "Name"),
        email:          col(row, "Email"),
        role:           col(row, "Role"),
        industry:       col(row, "Industry"),
        experience:     col(row, "Experience"),
        ageBand:        col(row, "Age Band"),
        country:        col(row, "Country"),
        biggestFear:    col(row, "Biggest Fear"),
        totalScore:     col(row, "Total Score"),
        riskCategory:   col(row, "Risk Category"),
        dominantPattern:col(row, "Dominant Pattern"),
        rawJson:        col(row, "Raw JSON")
      };
      for (var q = 1; q <= 25; q++) {
        item["q" + q] = col(row, "Q" + q);
      }
      rows.push(item);
    }

    // Newest first, limit 100
    rows = rows.reverse().slice(0, 100);

    return ContentService
      .createTextOutput(callback + "(" + JSON.stringify({ ok: true, rows: rows }) + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);

  } catch(err) {
    return ContentService
      .createTextOutput(callback + "(" + JSON.stringify({ ok: false, error: err.message }) + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
}
