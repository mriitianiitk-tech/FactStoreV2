/**
 * Fact Store v2 — Google Apps Script Backend
 * Reads CSV files from your Drive `notes/` folder + Master Google Sheet
 * (`Taxonomy`, `BranchNotes`, `Acronyms`) and supports PIN-protected quick edits.
 *
 * SETUP:
 * 1. Open https://script.google.com -> New Project -> paste this file into Code.gs
 * 2. Change SECRET_PIN below to your own personal PIN.
 * 3. Click Deploy -> New deployment -> Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web App URL (ends with /exec) and paste it into `DEFAULT_API_URL`
 *    in index.html (or enter it directly in the PWA Settings modal).
 */

const MASTER_SHEET_ID = "1EgHl5CoYOpuVfatRcN7_zd_isG5e6m_ToZNzLwXWbP0";
const NOTES_FOLDER_ID = "1mrkoExK2ia-aHvkC65_FouqLvbQhRTr0";
const FACTS_STORE_FOLDER_ID = "14bxnd6pbmkeo5ejbwI2g99jMs1Hy1i3_";
const SECRET_PIN = "CHANGE_ME_1234"; // <-- Change this before deploying!

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkPin(pin) {
  return String(pin || "").trim() === String(SECRET_PIN).trim();
}

function doGet(e) {
  try {
    const pin = e && e.parameter ? e.parameter.pin : "";
    if (!checkPin(pin)) {
      return jsonResponse({ ok: false, error: "Invalid PIN" });
    }

    const allNotebooks = listNotebooks();
    const rawParam = e && e.parameter && e.parameter.notebooks ? String(e.parameter.notebooks).trim() : "";
    const requested = rawParam
      ? rawParam.split(",").map(function (s) { return s.trim().toLowerCase(); }).filter(Boolean)
      : ["notes"];

    const selectedFolders = allNotebooks.filter(function (nb) {
      return requested.indexOf(nb.name.toLowerCase()) !== -1;
    });
    const foldersToRead = selectedFolders.length ? selectedFolders : allNotebooks.slice(0, 1);

    const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const taxonomy = readSheetObjects(ss, "Taxonomy");
    const branchNotes = readSheetObjects(ss, "BranchNotes");
    const acronyms = readSheetObjects(ss, "Acronyms");
    const aliases = readAliases_(ss);
    const csvResult = readAllNotesFiles(foldersToRead);

    return jsonResponse({
      ok: true,
      syncedAt: new Date().toISOString(),
      notebooks: allNotebooks.map(function (n) { return n.name; }),
      activeNotebooks: foldersToRead.map(function (n) { return n.name; }),
      taxonomy: taxonomy,
      branchNotes: branchNotes,
      acronyms: acronyms,
      aliases: aliases,
      facts: csvResult.facts,
      files: csvResult.files
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const body = JSON.parse(raw);

    if (!checkPin(body.pin)) {
      return jsonResponse({ ok: false, error: "Invalid PIN" });
    }

    const action = body.action;
    if (action === "add_fact") {
      return jsonResponse(handleAddFact(body));
    }
    if (action === "update_row_note") {
      return jsonResponse(handleUpdateRowNote(body));
    }
    if (action === "upsert_branch_note") {
      return jsonResponse(handleUpsertBranchNote(body));
    }
    if (action === "upsert_acronym") {
      return jsonResponse(handleUpsertAcronym(body));
    }
    if (action === "upsert_alias") {
      return jsonResponse(handleUpsertAlias(body));
    }
    if (action === "delete_alias") {
      return jsonResponse(handleDeleteAlias(body));
    }

    return jsonResponse({ ok: false, error: "Unknown action: " + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function readSheetObjects(ss, tabName) {
  const sheet = ss.getSheetByName(tabName);
  if (!sheet) return [];
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const headers = values[0].map(function (h) { return String(h).trim(); });
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const hasAny = row.some(function (c) { return String(c).trim() !== ""; });
    if (!hasAny) continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = String(row[j] || "").trim();
    }
    out.push(obj);
  }
  return out;
}

function listNotebooks() {
  const root = DriveApp.getFolderById(FACTS_STORE_FOLDER_ID);
  const iter = root.getFolders();
  const list = [];
  while (iter.hasNext()) {
    const f = iter.next();
    if (f.isTrashed()) continue;
    list.push({ id: f.getId(), name: f.getName() });
  }
  // Keep "notes" first, then alphabetical
  list.sort(function (a, b) {
    if (a.name.toLowerCase() === "notes") return -1;
    if (b.name.toLowerCase() === "notes") return 1;
    return a.name.localeCompare(b.name);
  });
  return list;
}

function readAllNotesFiles(foldersToRead) {
  const targets = (foldersToRead && foldersToRead.length)
    ? foldersToRead
    : [{ id: NOTES_FOLDER_ID, name: "notes" }];

  const facts = [];
  const files = [];

  for (let t = 0; t < targets.length; t++) {
    const nbName = targets[t].name;
    const folder = DriveApp.getFolderById(targets[t].id);
    const filesIter = folder.getFiles();

    while (filesIter.hasNext()) {
      const file = filesIter.next();
      if (file.isTrashed()) continue;
      const name = file.getName();
      const mime = file.getMimeType();
      const updated = file.getLastUpdated().toISOString();
      let rows = null;

      if (mime === MimeType.GOOGLE_SHEETS) {
        const s = SpreadsheetApp.openById(file.getId()).getSheets()[0];
        if (s) rows = s.getDataRange().getDisplayValues();
      } else if (name.toLowerCase().endsWith(".csv") || mime === "text/csv" || mime === "text/plain") {
        const content = file.getBlob().getDataAsString("UTF-8");
        if (content && content.trim()) {
          rows = Utilities.parseCsv(content);
        }
      }

      if (!rows || rows.length < 2) continue;

      const headers = rows[0].map(function (h) { return String(h).trim().toLowerCase(); });
      const idx = {
        l1: headers.indexOf("l1"),
        l2: headers.indexOf("l2"),
        l3: headers.indexOf("l3"),
        l4: headers.indexOf("l4"),
        attribute: headers.indexOf("attribute"),
        value: headers.indexOf("value"),
        as_of: headers.indexOf("as_of"),
        note: headers.indexOf("note")
      };
      if (idx.l1 === -1 || idx.attribute === -1 || idx.value === -1) continue;

      let count = 0;
      for (let r = 1; r < rows.length; r++) {
        const row = rows[r];
        const attr = String(row[idx.attribute] || "").trim();
        const val = String(row[idx.value] || "").trim();
        if (!attr && !val) continue;
        facts.push({
          L1: String(row[idx.l1] || "").trim(),
          L2: idx.l2 >= 0 ? String(row[idx.l2] || "").trim() : "",
          L3: idx.l3 >= 0 ? String(row[idx.l3] || "").trim() : "",
          L4: idx.l4 >= 0 ? String(row[idx.l4] || "").trim() : "",
          Attribute: attr,
          Value: val,
          As_Of: idx.as_of >= 0 ? String(row[idx.as_of] || "").trim() : "",
          Note: idx.note >= 0 ? String(row[idx.note] || "").trim() : "",
          _notebook: nbName,
          _file: name,
          _fileId: file.getId(),
          _fileUpdated: updated
        });
        count++;
      }
      files.push({ id: file.getId(), name: name, notebook: nbName, updated: updated, rows: count });
    }
  }

  return { facts: facts, files: files };
}

function csvEscape(val) {
  const s = String(val == null ? "" : val);
  if (/[",\r\n]/.test(s)) {
    return '"' + s.replace(/"/g, '""') + '"';
  }
  return s;
}

function serializeCsv(rows) {
  return rows.map(function (r) {
    return r.map(csvEscape).join(",");
  }).join("\r\n") + "\r\n";
}

function handleAddFact(body) {
  const f = body.fact || {};
  const l1 = String(f.L1 || "").trim();
  const l2 = String(f.L2 || "").trim();
  const l3 = String(f.L3 || "").trim();
  const l4 = String(f.L4 || "").trim();
  const attr = String(f.Attribute || "").trim();
  const val = String(f.Value || "").trim();
  const asOf = String(f.As_Of || "").trim();
  const note = String(f.Note || "").trim();

  if (!l1 || !attr || !val) {
    return { ok: false, error: "L1, Attribute, and Value are required." };
  }

  const folder = DriveApp.getFolderById(NOTES_FOLDER_ID);
  const fileName = "QuickNotes.csv";
  const iter = folder.getFilesByName(fileName);
  const newRow = [l1, l2, l3, l4, attr, val, asOf, note];

  if (iter.hasNext()) {
    const file = iter.next();
    const content = file.getBlob().getDataAsString("UTF-8");
    const rows = content.trim() ? Utilities.parseCsv(content) : [["L1", "L2", "L3", "L4", "Attribute", "Value", "As_Of", "Note"]];
    rows.push(newRow);
    file.setContent(serializeCsv(rows));
  } else {
    const rows = [["L1", "L2", "L3", "L4", "Attribute", "Value", "As_Of", "Note"], newRow];
    folder.createFile(fileName, serializeCsv(rows), MimeType.CSV);
  }

  // Ensure branch exists in Taxonomy tab
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const taxSheet = ss.getSheetByName("Taxonomy");
  if (taxSheet) {
    const vals = taxSheet.getDataRange().getDisplayValues();
    const key = [l1, l2, l3, l4].map(function (x) { return x.toLowerCase(); }).join("|");
    let exists = false;
    for (let i = 1; i < vals.length; i++) {
      const k = [vals[i][0], vals[i][1], vals[i][2], vals[i][3]].map(function (x) { return String(x || "").trim().toLowerCase(); }).join("|");
      if (k === key) { exists = true; break; }
    }
    if (!exists) {
      taxSheet.appendRow([l1, l2, l3, l4, asOf ? "Dynamic" : "Static", "Added via Fact Store PWA"]);
    }
  }

  return { ok: true, message: "Fact saved to QuickNotes.csv" };
}

function handleUpdateRowNote(body) {
  const fileId = body.fileId;
  const match = body.match || {};
  const newNote = String(body.note != null ? body.note : "").trim();
  const newValue = body.value != null ? String(body.value).trim() : null;

  if (!fileId) return { ok: false, error: "Missing fileId" };
  const file = DriveApp.getFileById(fileId);
  const mime = file.getMimeType();

  const targetKey = [match.L1, match.L2, match.L3, match.L4, match.Attribute, match.As_Of]
    .map(function (x) { return String(x || "").trim().toLowerCase(); }).join("|");

  if (mime === MimeType.GOOGLE_SHEETS) {
    const sheet = SpreadsheetApp.openById(fileId).getSheets()[0];
    const rows = sheet.getDataRange().getDisplayValues();
    const headers = rows[0].map(function (h) { return String(h).trim().toLowerCase(); });
    const noteCol = headers.indexOf("note");
    const valCol = headers.indexOf("value");
    for (let r = 1; r < rows.length; r++) {
      const k = [
        rows[r][headers.indexOf("l1")],
        rows[r][headers.indexOf("l2")],
        rows[r][headers.indexOf("l3")],
        rows[r][headers.indexOf("l4")],
        rows[r][headers.indexOf("attribute")],
        rows[r][headers.indexOf("as_of")]
      ].map(function (x) { return String(x || "").trim().toLowerCase(); }).join("|");
      if (k === targetKey) {
        if (noteCol >= 0) sheet.getRange(r + 1, noteCol + 1).setValue(newNote);
        if (newValue !== null && valCol >= 0) sheet.getRange(r + 1, valCol + 1).setValue(newValue);
        return { ok: true, message: "Updated row in Google Sheet" };
      }
    }
    return { ok: false, error: "Matching row not found" };
  }

  const content = file.getBlob().getDataAsString("UTF-8");
  const rows = Utilities.parseCsv(content);
  const headers = rows[0].map(function (h) { return String(h).trim().toLowerCase(); });
  const idx = {
    l1: headers.indexOf("l1"),
    l2: headers.indexOf("l2"),
    l3: headers.indexOf("l3"),
    l4: headers.indexOf("l4"),
    attr: headers.indexOf("attribute"),
    val: headers.indexOf("value"),
    as_of: headers.indexOf("as_of"),
    note: headers.indexOf("note")
  };

  for (let r = 1; r < rows.length; r++) {
    const k = [
      rows[r][idx.l1],
      idx.l2 >= 0 ? rows[r][idx.l2] : "",
      idx.l3 >= 0 ? rows[r][idx.l3] : "",
      idx.l4 >= 0 ? rows[r][idx.l4] : "",
      rows[r][idx.attr],
      idx.as_of >= 0 ? rows[r][idx.as_of] : ""
    ].map(function (x) { return String(x || "").trim().toLowerCase(); }).join("|");
    if (k === targetKey) {
      if (idx.note >= 0) rows[r][idx.note] = newNote;
      if (newValue !== null && idx.val >= 0) rows[r][idx.val] = newValue;
      file.setContent(serializeCsv(rows));
      return { ok: true, message: "Updated row in " + file.getName() };
    }
  }
  return { ok: false, error: "Matching row not found in " + file.getName() };
}

function handleUpsertBranchNote(body) {
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const sheet = ss.getSheetByName("BranchNotes");
  if (!sheet) return { ok: false, error: "BranchNotes tab not found" };

  const l1 = String(body.L1 || "").trim();
  const l2 = String(body.L2 || "").trim();
  const l3 = String(body.L3 || "").trim();
  const l4 = String(body.L4 || "").trim();
  const note = String(body.Branch_Note || "").trim();
  const source = String(body.Source || "PWA edit").trim();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

  const vals = sheet.getDataRange().getDisplayValues();
  const target = [l1, l2, l3, l4].map(function (x) { return x.toLowerCase(); }).join("|");

  for (let i = 1; i < vals.length; i++) {
    const k = [vals[i][0], vals[i][1], vals[i][2], vals[i][3]]
      .map(function (x) { return String(x || "").trim().toLowerCase(); }).join("|");
    if (k === target) {
      sheet.getRange(i + 1, 5, 1, 3).setValues([[note, source, today]]);
      return { ok: true, message: "Branch note updated" };
    }
  }
  sheet.appendRow([l1, l2, l3, l4, note, source, today]);
  return { ok: true, message: "Branch note added" };
}

function handleUpsertAcronym(body) {
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const sheet = ss.getSheetByName("Acronyms");
  if (!sheet) return { ok: false, error: "Acronyms tab not found" };

  const code = String(body.Code || "").trim().toUpperCase();
  const expansion = String(body.Expansion || "").trim();
  const scope = String(body.Scope_L1 || "").trim();
  if (!code || !expansion) return { ok: false, error: "Code and Expansion are required" };

  const vals = sheet.getDataRange().getDisplayValues();
  for (let i = 1; i < vals.length; i++) {
    const rowCode = String(vals[i][0] || "").trim().toUpperCase();
    const rowScope = String(vals[i][2] || "").trim().toLowerCase();
    if (rowCode === code && rowScope === scope.toLowerCase()) {
      sheet.getRange(i + 1, 2, 1, 2).setValues([[expansion, scope]]);
      return { ok: true, message: "Acronym updated" };
    }
  }
  sheet.appendRow([code, expansion, scope]);
  return { ok: true, message: "Acronym added" };
}

function readAliases_(ss) {
  const sheet = ss.getSheetByName("Aliases");
  if (!sheet) return [];
  const vals = sheet.getDataRange().getValues();
  if (vals.length < 2) return [];
  const headers = vals[0].map(function (h) { return String(h || "").trim(); });
  const termsIdx = headers.indexOf("Group_Terms");
  const scopeIdx = headers.indexOf("Scope_L1");
  if (termsIdx === -1) return [];
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const terms = String(vals[i][termsIdx] || "").trim();
    if (!terms) continue;
    out.push({
      Group_Terms: terms,
      Scope_L1: scopeIdx !== -1 ? String(vals[i][scopeIdx] || "").trim() : ""
    });
  }
  return out;
}

function handleUpsertAlias(body) {
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const newTerms = String(body.Group_Terms || "").trim();
  const newScope = String(body.Scope_L1 || "").trim();
  if (!newTerms) return { ok: false, error: "Group_Terms is required" };

  let sheet = ss.getSheetByName("Aliases");
  if (!sheet) {
    sheet = ss.insertSheet("Aliases");
    sheet.appendRow(["Group_Terms", "Scope_L1"]);
  }

  const oldTerms = String(body.oldTerms || "").trim().toLowerCase();
  const oldScope = String(body.oldScope || "").trim().toLowerCase();
  const vals = sheet.getDataRange().getValues();
  let updated = false;

  if (oldTerms) {
    for (let i = 1; i < vals.length; i++) {
      const rt = String(vals[i][0] || "").trim().toLowerCase();
      const rs = String(vals[i][1] || "").trim().toLowerCase();
      if (rt === oldTerms && rs === oldScope) {
        sheet.getRange(i + 1, 1, 1, 2).setValues([[newTerms, newScope]]);
        updated = true;
        break;
      }
    }
  }
  if (!updated) sheet.appendRow([newTerms, newScope]);
  return { ok: true, message: updated ? "Alias group updated" : "Alias group added" };
}

function handleDeleteAlias(body) {
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const targetTerms = String(body.Group_Terms || "").trim().toLowerCase();
  const targetScope = String(body.Scope_L1 || "").trim().toLowerCase();
  const sheet = ss.getSheetByName("Aliases");
  if (sheet) {
    const vals = sheet.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      const rt = String(vals[i][0] || "").trim().toLowerCase();
      const rs = String(vals[i][1] || "").trim().toLowerCase();
      if (rt === targetTerms && rs === targetScope) {
        sheet.deleteRow(i + 1);
        break;
      }
    }
  }
  return { ok: true, message: "Alias group deleted" };
}
