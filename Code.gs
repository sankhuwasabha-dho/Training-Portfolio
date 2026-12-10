// ============================================================
//  Health Office Sankhuwasabha – Training Registration Backend
//  Two-sheet model:  submission_pending  →  submission_approved
//  Google Apps Script  |  Paste into script.google.com
// ============================================================

const PENDING_SHEET  = "submission_pending";
const APPROVED_SHEET = "submission_approved";

// Notification recipient(s) — emailed on every new pending submission
const ADMIN_EMAILS = [
  "dpesh.stha2016@gmail.com"
];

// Column order — matches form.html field order exactly
const COLUMNS = [
  "submitted_at", "status",
  // Training Information
  "training_name", "role", "training_site", "training_province", "training_district",
  "start_date", "end_date", "fiscal_year",
  // Personal Information
  "name_english", "name_nepali", "sex", "sex_other", "dob_bs",
  // Permanent Address
  "perm_province", "perm_district", "perm_local_level", "perm_ward",
  "contact", "email",
  // Caste
  "caste", "caste_other",
  // Cadre
  "cadre", "cadre_other", "qualification",
  // Sponsored
  "sponsor", "sponsor_details",
  // Working Place
  "work_office", "work_district", "work_province", "work_local_level",
  "work_contact", "designation", "level",
  "pis_no", "citizenship", "council_reg"
];

const STATUS_COL = COLUMNS.indexOf("status") + 1; // 1-based column index

// ── HTTP entry points ──────────────────────────────────────
function doGet(e)  { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  const action = (e && e.parameter && e.parameter.action) || "get";
  let result;
  try {
    if (action === "get")  result = getData();
    if (action === "add")  result = addRecord(e);
    if (action === "init") result = initSheets();
  } catch(err) {
    result = { error: err.message };
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// Only these columns leave the Sheet — the ones index.html reads. Anyone can
// call this web app, so never add ID numbers, date of birth, caste etc.
const PUBLIC_COLUMNS = [
  "training_name", "name_english", "name_nepali", "work_local_level",
  "perm_local_level", "work_office", "designation", "level", "qualification",
  "contact", "email", "fiscal_year", "start_date"
];

// ── Return all approved rows for public portfolio ──────────
function getData() {
  const sheet = getOrCreateSheet(APPROVED_SHEET);
  const rows  = sheet.getDataRange().getValues();
  if (rows.length < 2) return { data: [] };

  const headers = rows[0];
  const data = rows.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { if (PUBLIC_COLUMNS.includes(h)) obj[h] = row[i]; });
    return obj;
  });
  return { data };
}

// ── New submission → pending sheet ─────────────────────────
function addRecord(e) {
  let body = {};
  try {
    if (e.postData && e.postData.contents) body = JSON.parse(e.postData.contents);
    else if (e.parameter) body = e.parameter;
  } catch(_) { body = e.parameter || {}; }

  if (body.website || body.url_field) return { success: true }; // honeypot

  const sheet = getOrCreateSheet(PENDING_SHEET);
  const row   = COLUMNS.map(col => {
    if (col === "submitted_at") return new Date().toLocaleString("en-GB");
    if (col === "status")       return "Pending";
    return body[col] !== undefined ? body[col] : "";
  });

  sheet.appendRow(row);
  notifyAdmins(body);
  return { success: true };
}

// ── Email alert when a new submission arrives ──────────────
function notifyAdmins(data) {
  try {
    const subject = "New Training Registration – " + (data.name_english || "Unknown");
    const body = [
      "A new training registration has been submitted and is awaiting approval.",
      "",
      "Name        : " + (data.name_english || "–"),
      "Designation : " + (data.designation || "–"),
      "Office      : " + (data.work_office || "–"),
      "Local Level : " + (data.work_local_level || "–"),
      "Training    : " + (data.training_name || "–"),
      "Role        : " + (data.role || "–"),
      "Dates       : " + (data.start_date || "–") + " to " + (data.end_date || "–"),
      "Contact     : " + (data.contact || "–"),
      "Email       : " + (data.email || "–"),
      "",
      "To approve:",
      "1. Open the Google Sheet → submission_pending tab.",
      "2. Find this row.",
      "3. Change Status from 'Pending' to 'Approved'.",
      "",
      "The row will automatically move to submission_approved and appear on the public portfolio."
    ].join("\n");

    MailApp.sendEmail(ADMIN_EMAILS.join(","), subject, body);
  } catch(_) {}
}

// ── Auto-move row when status flipped to Approved ──────────
// Simple onEdit trigger fires automatically; no setup needed.
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== PENDING_SHEET) return;

  const row = e.range.getRow();
  if (row < 2) return; // header

  if (e.range.getColumn() !== STATUS_COL) return;
  const newValue = String(e.value || "").trim().toLowerCase();
  if (newValue !== "approved") return;

  // Read full row
  const rowData = sheet.getRange(row, 1, 1, COLUMNS.length).getValues()[0];
  // Force status to "Approved" (canonical capitalization)
  rowData[STATUS_COL - 1] = "Approved";

  // Append to approved sheet
  const approved = getOrCreateSheet(APPROVED_SHEET);
  approved.appendRow(rowData);

  // Delete row from pending
  sheet.deleteRow(row);
}

// ── Sheet helpers ──────────────────────────────────────────
function getOrCreateSheet(name) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, COLUMNS.length).setValues([COLUMNS]);
    styleHeader(sheet);
  }
  return sheet;
}

function styleHeader(sheet) {
  const hr = sheet.getRange(1, 1, 1, COLUMNS.length);
  hr.setBackground("#1a3c6e");
  hr.setFontColor("#ffffff");
  hr.setFontWeight("bold");
  sheet.setFrozenRows(1);
  sheet.getRange(1, STATUS_COL).setBackground("#c0392b");
  sheet.setColumnWidth(STATUS_COL, 100);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Pending", "Approved", "Rejected"], true)
    .build();
  sheet.getRange(2, STATUS_COL, 1000, 1).setDataValidation(rule);
}

function initSheets() {
  getOrCreateSheet(PENDING_SHEET);
  getOrCreateSheet(APPROVED_SHEET);
  return { success: true, message: "Initialized " + PENDING_SHEET + " and " + APPROVED_SHEET };
}

// ============================================================
//  ONE-TIME MIGRATION FROM OLD "Submissions" TAB → TWO SHEETS
// ============================================================
// USAGE: in the Apps Script editor, select function "migrateOnce"
//        from the dropdown, click Run, authorize if asked.
//        After it completes, you may delete the old "Submissions"
//        tab manually.
function migrateOnce() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const old = ss.getSheetByName("Submissions");
  if (!old) {
    SpreadsheetApp.getUi().alert("No 'Submissions' tab found. Nothing to migrate.");
    return;
  }

  const data = old.getDataRange().getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert("'Submissions' tab is empty. Nothing to migrate.");
    return;
  }

  const headers = data[0];
  const statusIdx = headers.indexOf("status");
  if (statusIdx === -1) {
    SpreadsheetApp.getUi().alert("Couldn't find 'status' column in Submissions header.");
    return;
  }

  const pending  = getOrCreateSheet(PENDING_SHEET);
  const approved = getOrCreateSheet(APPROVED_SHEET);

  const pendingRows  = [];
  const approvedRows = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = String(row[statusIdx] || "").trim().toLowerCase();
    if (status === "approved")     approvedRows.push(row);
    else if (status === "pending") pendingRows.push(row);
    // Rejected / blank / other → skip (left in old sheet for review)
  }

  if (approvedRows.length > 0) {
    approved.getRange(approved.getLastRow() + 1, 1, approvedRows.length, COLUMNS.length).setValues(approvedRows);
  }
  if (pendingRows.length > 0) {
    pending.getRange(pending.getLastRow() + 1, 1, pendingRows.length, COLUMNS.length).setValues(pendingRows);
  }

  SpreadsheetApp.getUi().alert(
    "Migration complete.\n\n" +
    approvedRows.length + " rows → " + APPROVED_SHEET + "\n" +
    pendingRows.length  + " rows → " + PENDING_SHEET + "\n\n" +
    "You can now delete the old 'Submissions' tab if everything looks correct."
  );
}

// ============================================================
//  MASTER LIST SMART MERGE (importMasterList)
// ============================================================
// USAGE:
//   1. In your Google Sheet: File → Import → Upload the file
//      "Compiled Training Master List.xlsx" → Import location:
//      "Insert new sheet(s)". A new tab "Master Training List"
//      appears.
//   2. In Apps Script editor, pick "importMasterList" from the
//      function dropdown, click Run.
//   3. Popup shows enriched/added counts.
//   4. Delete the "Master Training List" tab after you're happy.
//
// Behaviour:
//  • Dedup key = contact + normalize(training_name);
//    fallback = normalize(name) + normalize(training_name).
//    normalize = lowercase, strip non-alphanumeric.
//  • Match found → non-destructively enrich (fill blank cells only).
//  • No match  → append with status="Approved",
//                submitted_at="Master List Import".
//  • Batch/Session Label is concatenated into training_site
//    ("Venue — BatchLabel") so no schema change is needed.
//  • Test scores, remarks, source-file metadata are dropped.
function importMasterList() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();

  // Case-insensitive lookup — the XLSX import may capitalize the tab name differently
  const wantedNames = ["master training list", "masterimport", "master list"];
  let src = null;
  ss.getSheets().forEach(s => {
    if (!src && wantedNames.indexOf(s.getName().trim().toLowerCase()) !== -1) src = s;
  });
  if (!src) throw new Error('Import the XLSX first — need a tab named "Master Training List" (case-insensitive).');

  const data = src.getDataRange().getValues();
  if (data.length < 2) throw new Error("Master source tab is empty.");

  const srcHeaders = data[0];
  const sIdx = {};
  srcHeaders.forEach((h, i) => { sIdx[String(h).trim()] = i; });

  const REQ = ["Training Program", "Participant Name (raw)"];
  REQ.forEach(c => {
    if (sIdx[c] === undefined) throw new Error('Master header missing: ' + c);
  });

  const dest = getOrCreateSheet(APPROVED_SHEET);
  const destData = dest.getDataRange().getValues();
  const destHeaders = destData[0];
  const H = {};
  destHeaders.forEach((h, i) => { H[h] = i; });

  const norm = s => String(s == null ? "" : s).toLowerCase().replace(/[^a-z0-9]/g, "");
  const trim = s => String(s == null ? "" : s).trim();

  // Build dedup indexes on existing approved rows
  const byContact = new Map();
  const byName    = new Map();
  for (let r = 1; r < destData.length; r++) {
    const tnorm  = norm(destData[r][H["training_name"]]);
    const contact = trim(destData[r][H["contact"]]);
    const nnorm  = norm(destData[r][H["name_english"]]);
    if (contact && tnorm) byContact.set(contact + "|" + tnorm, r);
    if (nnorm && tnorm)   byName.set(nnorm + "|" + tnorm, r);
  }

  let enriched = 0;
  let added    = 0;
  const newRows = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const trainingName = trim(row[sIdx["Training Program"]]);
    const name         = trim(row[sIdx["Participant Name (raw)"]]);
    const contact      = trim(row[sIdx["Contact Number"]]);
    if (!trainingName || !name) continue;

    const venue = trim(row[sIdx["Venue"]]);
    const batch = trim(row[sIdx["Batch/Session Label"]]);
    let trainingSite = venue;
    if (venue && batch) trainingSite = venue + " — " + batch;
    else if (!venue && batch) trainingSite = batch;

    const master = {
      training_name:    trainingName,
      start_date:       trim(row[sIdx["Start Date (BS)"]]),
      end_date:         trim(row[sIdx["End Date (BS)"]]),
      training_site:    trainingSite,
      work_local_level: trim(row[sIdx["Local Level (canonical)"]]),
      work_office:      trim(row[sIdx["HF Name"]]),
      designation:      trim(row[sIdx["Post/Designation"]]),
      perm_local_level: trim(row[sIdx["Permanent Address"]]),
      contact:          contact,
      council_reg:      trim(row[sIdx["Council/Registration No."]]),
      name_english:     name
    };

    // Match?
    const tnorm = norm(trainingName);
    let existingR = contact ? byContact.get(contact + "|" + tnorm) : undefined;
    if (existingR === undefined) existingR = byName.get(norm(name) + "|" + tnorm);

    if (existingR !== undefined) {
      // Enrich in place (fill blank cells only) — mutate destData buffer
      let anyChange = false;
      for (const col in master) {
        const val = master[col];
        if (!val) continue;
        const c = H[col];
        if (c === undefined) continue;
        const cur = destData[existingR][c];
        if (cur === "" || cur === null || cur === undefined) {
          destData[existingR][c] = val;
          anyChange = true;
        }
      }
      if (anyChange) enriched++;
    } else {
      const baseRow = {
        submitted_at:      "Master List Import",
        status:            "Approved",
        role:              "Participant",
        training_province: "Koshi",
        training_district: "Sankhuwasabha",
        perm_province:     "Koshi",
        perm_district:     "Sankhuwasabha",
        work_province:     "Koshi",
        work_district:     "Sankhuwasabha"
      };
      Object.assign(baseRow, master);
      const arr = COLUMNS.map(c => baseRow[c] !== undefined ? baseRow[c] : "");
      newRows.push(arr);
      added++;
    }
  }

  // Batch write enrichment updates
  if (enriched > 0 && destData.length > 1) {
    dest.getRange(2, 1, destData.length - 1, COLUMNS.length).setValues(destData.slice(1));
  }
  // Batch append new rows
  if (newRows.length > 0) {
    const startRow = dest.getLastRow() + 1;
    dest.getRange(startRow, 1, newRows.length, COLUMNS.length).setValues(newRows);
  }

  SpreadsheetApp.getUi().alert(
    "Master List import complete.\n\n" +
    "Enriched " + enriched + " existing rows.\n" +
    "Added "    + added    + " new rows.\n" +
    "Master rows read: " + (data.length - 1)
  );
}

// ============================================================
//  ONE-SHOT CSV IMPORT (historical bulk data, status=Approved)
// ============================================================
// USAGE:
//   1. Create a tab named exactly "RawImport" in this Sheet.
//   2. File → Import → Upload → "training information.csv" →
//      Import location: Replace current sheet → Comma separator.
//   3. In Apps Script editor, run function "importHistoricalCsv".
//   4. After completion you may delete the RawImport tab.
function importHistoricalCsv() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName("RawImport");
  if (!src) throw new Error('Create a sheet named "RawImport" and paste the CSV contents there first.');

  const data = src.getDataRange().getValues();
  if (data.length < 2) throw new Error("RawImport tab is empty.");

  const srcHeaders = data[0];
  const idx = {};
  srcHeaders.forEach((h, i) => { idx[String(h).trim()] = i; });

  const TRAININGS = [
    "PEN","CNSI","HMIS","DHIS2","STP","ENT","Implant","IUCD","CoFP",
    "MA","SBA","RUSG","Immunization","TB modular","PMTCT","PAMSv2","CBIMNCI","Mental Health"
  ];

  const dest = getOrCreateSheet(APPROVED_SHEET);
  const now  = "Historical Import";
  const newRows = [];

  for (let i = 1; i < data.length; i++) {
    const row  = data[i];
    const name = String(row[idx["Name of HW"]] || "").trim();
    if (!name) continue;

    const baseRow = {
      submitted_at:      now,
      status:            "Approved",
      role:              "Participant",
      training_province: "Koshi",
      training_district: "Sankhuwasabha",
      name_english:      name,
      perm_province:     "Koshi",
      perm_district:     "Sankhuwasabha",
      perm_local_level:  String(row[idx["Local Level"]] || ""),
      contact:           String(row[idx["Contact No"]]  || ""),
      email:             String(row[idx["Email ID"]]    || ""),
      qualification:     String(row[idx["Qualification"]] || ""),
      work_office:       String(row[idx["HF Name"]]     || ""),
      work_district:     "Sankhuwasabha",
      work_province:     "Koshi",
      work_local_level:  String(row[idx["Local Level"]] || ""),
      designation:       String(row[idx["Post"]]        || ""),
      level:             String(row[idx["Level"]]       || "")
    };

    TRAININGS.forEach(t => {
      const val = String(row[idx[t]] || "").toLowerCase().trim();
      if (val !== "yes") return;
      const merged = Object.assign({}, baseRow, { training_name: t });
      const arr = COLUMNS.map(c => merged[c] !== undefined ? merged[c] : "");
      newRows.push(arr);
    });
  }

  if (newRows.length === 0) {
    SpreadsheetApp.getUi().alert("No 'Yes'-marked trainings found in RawImport. Nothing imported.");
    return;
  }

  const startRow = dest.getLastRow() + 1;
  dest.getRange(startRow, 1, newRows.length, COLUMNS.length).setValues(newRows);

  SpreadsheetApp.getUi().alert("Imported " + newRows.length + " approved rows into " + APPROVED_SHEET + ".");
}

// ============================================================
//  PRE-BUILT ROW IMPORT (importPreparedRows)
// ============================================================
// For rows already prepared in this sheet's own schema — e.g. the TSVs under
// data/imports/ in the repo, built from the attendance workbooks.
//
// USAGE:
//   1. File → Import → Upload the .tsv → Import location: "Insert new sheet(s)",
//      Separator type: Tab. A new tab appears; rename it to "RowsImport".
//   2. Apps Script editor → run "importPreparedRows".
//   3. Popup reports added / skipped counts.
//   4. Delete the RowsImport tab once you're happy.
//
// Behaviour:
//  • The source header must match COLUMNS exactly — this is a straight append,
//    not a field mapping, so a mismatch is a hard error rather than silent
//    misalignment.
//  • Dedup key = normalize(name) + normalize(training_name) + fiscal_year +
//    ward, so re-running is safe. Ward is part of the key because two FCHVs
//    can share a name and have no phone number, and they are different people.
//  • Rows are appended as-is; status/submitted_at come from the file.
function importPreparedRows() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName("RowsImport");
  if (!src) throw new Error('Import the .tsv first — need a tab named "RowsImport".');

  const data = src.getDataRange().getValues();
  if (data.length < 2) throw new Error("RowsImport tab is empty.");

  const srcHeaders = data[0].map(h => String(h).trim());
  const mismatch = COLUMNS.filter((c, i) => srcHeaders[i] !== c);
  if (srcHeaders.length !== COLUMNS.length || mismatch.length > 0) {
    throw new Error("RowsImport header does not match the sheet schema. Expected " +
                    COLUMNS.length + " columns starting: " + COLUMNS.slice(0, 4).join(", ") +
                    ". Mismatched: " + (mismatch.join(", ") || "column count"));
  }

  const dest = getOrCreateSheet(APPROVED_SHEET);
  const destData = dest.getDataRange().getValues();
  const H = {};
  destData[0].forEach((h, i) => { H[h] = i; });

  const norm = s => String(s == null ? "" : s).toLowerCase().replace(/[^a-z0-9]/g, "");
  const keyOf = (row, idx) => [
    norm(row[idx["name_english"]]),
    norm(row[idx["training_name"]]),
    String(row[idx["fiscal_year"]] || "").trim(),
    String(row[idx["perm_ward"]]   || "").trim()
  ].join("|");

  const seen = new Set();
  for (let r = 1; r < destData.length; r++) {
    if (destData[r][H["name_english"]]) seen.add(keyOf(destData[r], H));
  }

  const S = {};
  srcHeaders.forEach((h, i) => { S[h] = i; });

  const newRows = [];
  let skipped = 0;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!String(row[S["name_english"]] || "").trim()) continue;
    const k = keyOf(row, S);
    if (seen.has(k)) { skipped++; continue; }
    seen.add(k);
    newRows.push(COLUMNS.map((c, j) => row[j] == null ? "" : row[j]));
  }

  if (newRows.length > 0) {
    dest.getRange(dest.getLastRow() + 1, 1, newRows.length, COLUMNS.length).setValues(newRows);
  }

  SpreadsheetApp.getUi().alert(
    "Prepared-row import complete.\n\n" +
    "Added "   + newRows.length + " new rows to " + APPROVED_SHEET + ".\n" +
    "Skipped " + skipped        + " already present.\n" +
    "Source rows read: " + (data.length - 1)
  );
}
