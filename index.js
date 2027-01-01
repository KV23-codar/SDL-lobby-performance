const CADRE_SHEET_NAME = "CADRE";
const CADRE_RANGE = "A1:E33";

const TARGET_SPREADSHEET_NAME = "Lobby Performance";
const TARGET_DATA_SHEET_NAME = "DATA";
const ALLOWED_SHIFT_ROLES = ["OWNER", "I/C CC - SHIFT", "I/C CC - LONG HRS"];

const EXPECTED_ROLES = [
  "CC / SHIFT",
  "CC / YARD POOL",
  "CC / L.HRS",
  "TLC / MAIN",
  "TLC / L.HRS",
  "TLC / COCHING",
  "LOCO MAINTANCE",
  "NKJ MONITORING",
  "CLI / STALLING",
  "CLI / SPARMV",
  "I/C CC - SHIFT",
  "I/C CC - LONG HRS"
];

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getTargetSpreadsheet() {
  const activeSS = SpreadsheetApp.getActiveSpreadsheet();
  if (activeSS && activeSS.getName().trim().toUpperCase() === TARGET_SPREADSHEET_NAME.toUpperCase()) {
    return activeSS;
  }

  const files = DriveApp.getFilesByName(TARGET_SPREADSHEET_NAME);
  if (files.hasNext()) return Spreadsheet.open(files.next());

  const allSpreadsheets = DriveApp.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (allSpreadsheets.hasNext()) {
    const file = allSpreadsheets.next();
    const normName = file.getName().replace(/\s+/g, "").toUpperCase();
    if (normName === "LOBBYPERFORMANCE" || normName === "LOOBYPERFORMANCE") {
      return Spreadsheet.open(file);
    }
  }

  if (activeSS) return activeSS;
  throw new Error(`Spreadsheet "${TARGET_SPREADSHEET_NAME}" not found.`);
}

function getSheetCaseInsensitive(ss, targetName) {
  const exact = ss.getSheetByName(targetName);
  if (exact) return exact;
  const upperTarget = String(targetName || "").trim().toUpperCase();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().trim().toUpperCase() === upperTarget) return sheets[i];
  }
  return null;
}

function extractColumnPairDirectory(sheet, nameColIndex, mobileColIndex) {
  const maxRows = Math.max(sheet.getLastRow(), 1);
  const startCol = Math.min(nameColIndex, mobileColIndex);
  const numCols = Math.abs(mobileColIndex - nameColIndex) + 1;
  const values = sheet.getRange(1, startCol, maxRows, numCols).getDisplayValues();
  const nameOffset = nameColIndex - startCol;
  const mobileOffset = mobileColIndex - startCol;

  const directory = [];
  const seenNames = new Set();

  for (let i = 0; i < values.length; i++) {
    const upperName = String(values[i][nameOffset] || "").trim().toUpperCase();
    const rawMobile = String(values[i][mobileOffset] || "").trim();
    if (!upperName || ["NAME", "STAFF NAME", "MOBILE", "MOBILE NO.", "MOBILE NO"].includes(upperName)) continue;
    if (!seenNames.has(upperName)) {
      seenNames.add(upperName);
      directory.push({ name: upperName, mobile: rawMobile });
    }
  }
  return directory;
}

function sliceGridByRowRange(grid33, startRow1Based, endRow1Based) {
  return grid33.slice(Math.max(0, startRow1Based - 1), Math.min(grid33.length, endRow1Based));
}

function getLatestShiftRecordFromDataSheet() {
  try {
    const targetSS = getTargetSpreadsheet();
    const dataSheet = getSheetCaseInsensitive(targetSS, TARGET_DATA_SHEET_NAME);
    if (!dataSheet) return null;

    const lastRow = dataSheet.getLastRow();
    const lastCol = Math.max(dataSheet.getLastColumn(), 3 + EXPECTED_ROLES.length * 2);
    if (lastRow < 2) return null;

    const allValues = dataSheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
    let lastNonEmptyRow = null;
    let lastNonEmptyRowNumber = null;

    for (let i = allValues.length - 1; i >= 0; i--) {
      const row = allValues[i];
      const cellD = String(row[3] || "").trim().toUpperCase();
      if (cellD === "CC / SHIFT") continue;
      if (row.some((cell) => String(cell || "").trim() !== "")) {
        lastNonEmptyRow = row;
        lastNonEmptyRowNumber = i + 2;
        break;
      }
    }
    if (!lastNonEmptyRow) return null;

    const staff = EXPECTED_ROLES.map((roleLabel, idx) => ({
      role: roleLabel,
      name: String(lastNonEmptyRow[3 + idx * 2] || "").trim().toUpperCase(),
      mobile: String(lastNonEmptyRow[4 + idx * 2] || "").trim()
    }));

    return {
      spreadsheet: targetSS.getName(),
      sheetName: dataSheet.getName(),
      rowNumber: lastNonEmptyRowNumber,
      date: String(lastNonEmptyRow[1] || "").trim(),
      shift: String(lastNonEmptyRow[2] || "").trim(),
      staff: staff
    };
  } catch (err) {
    return null;
  }
}

function verifyShiftChangeAuth(auth, dataSheet) {
  if (!auth) throw new Error("Unauthorized: Authorization info missing.");
  const role = String(auth.role || "").trim().toUpperCase();
  if (!ALLOWED_SHIFT_ROLES.includes(role)) {
    throw new Error("Unauthorized: Only OWNER, I/C CC - SHIFT, or I/C CC - LONG HRS are allowed.");
  }

  const props = PropertiesService.getScriptProperties();
  const ownerPin = String(props.getProperty("OWNER_PIN") || "2520").trim();
  const icShiftPin = String(props.getProperty("IC_CC_SHIFT_PIN") || "2222").trim();
  const icLongPin = String(props.getProperty("IC_CC_LONG_PIN") || "3333").trim();

  const pin = String(auth.pin || "").trim();
  const name = String(auth.name || "").trim().toUpperCase();

  if (role === "OWNER") {
    if (pin !== ownerPin) throw new Error("Invalid OWNER PIN.");
    return;
  }

  const expectedPin = role === "I/C CC - SHIFT" ? icShiftPin : icLongPin;
  if (pin !== expectedPin) throw new Error("Invalid I/C CC PIN.");

  const lastRow = dataSheet.getLastRow();
  const totalCols = 3 + EXPECTED_ROLES.length * 2;
  if (lastRow >= 2 && dataSheet.getLastColumn() >= totalCols) {
    const rowVals = dataSheet.getRange(lastRow, 1, 1, totalCols).getDisplayValues()[0];
    const roleIndex = role === "I/C CC - SHIFT" ? 10 : 11;
    const sheetDutyName = String(rowVals[3 + roleIndex * 2] || "").trim().toUpperCase();
    if (sheetDutyName && sheetDutyName !== name) {
      throw new Error(`Unauthorized: Name mismatch for ${role}.`);
    }
  }
}

function doGet(e) {
  try {
    const ss = getTargetSpreadsheet();
    const sheet = getSheetCaseInsensitive(ss, CADRE_SHEET_NAME);
    if (!sheet) return jsonOut({ ok: false, error: `Sheet "${CADRE_SHEET_NAME}" not found.` });

    const fullRangeData = sheet.getRange(CADRE_RANGE).getDisplayValues();
    return jsonOut({
      ok: true,
      spreadsheet: ss.getName(),
      sheet: CADRE_SHEET_NAME,
      range: CADRE_RANGE,
      grid: fullRangeData,
      parts: {
        part1: { range: "A1:E10", rows: sliceGridByRowRange(fullRangeData, 1, 10) },
        part2: { range: "A12:E19", rows: sliceGridByRowRange(fullRangeData, 12, 19) },
        part3: { range: "A21:E27", rows: sliceGridByRowRange(fullRangeData, 21, 27) },
        part4: { range: "A29:E33", rows: sliceGridByRowRange(fullRangeData, 29, 33) }
      },
      latestShiftRecord: getLatestShiftRecordFromDataSheet(),
      directories: {
        cc: extractColumnPairDirectory(sheet, 7, 8),
        tlc: extractColumnPairDirectory(sheet, 9, 10),
        locoMaint: extractColumnPairDirectory(sheet, 11, 12),
        cli: extractColumnPairDirectory(sheet, 13, 14)
      },
      updatedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    if (!e?.postData?.contents) {
      return jsonOut({ ok: false, error: "Empty POST payload." });
    }

    const payload = JSON.parse(e.postData.contents);

    if (payload.action === "verifyAuth") {
      const ss = getTargetSpreadsheet();
      const sheetName = payload.sheetName || TARGET_DATA_SHEET_NAME;
      const sheet = getSheetCaseInsensitive(ss, sheetName);
      if (!sheet) return jsonOut({ ok: false, error: `Sheet "${sheetName}" not found.` });

      verifyShiftChangeAuth(payload.auth, sheet);
      return jsonOut({ ok: true, verified: true });
    }

    if (payload.action === "shiftChange") {
      const ss = getTargetSpreadsheet();
      const sheetName = payload.sheetName || TARGET_DATA_SHEET_NAME;
      const sheet = getSheetCaseInsensitive(ss, sheetName);
      if (!sheet) return jsonOut({ ok: false, error: `Sheet "${sheetName}" not found.` });

      verifyShiftChangeAuth(payload.auth, sheet);

      const roleMap = new Map();
      (Array.isArray(payload.staff) ? payload.staff : []).forEach((item) => {
        const key = String(item.role || "").trim().toUpperCase();
        if (key) {
          roleMap.set(key, {
            name: String(item.name || "").trim().toUpperCase(),
            mobile: String(item.mobile || "").trim()
          });
        }
      });

      const tz = Session.getScriptTimeZone() || "Asia/Kolkata";
      const timestampStr = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm:ss");

      const singleRow = [timestampStr, String(payload.date || "").trim(), String(payload.shift || "").trim()];
      EXPECTED_ROLES.forEach((roleLabel) => {
        const match =
          roleMap.get(roleLabel.toUpperCase()) ||
          (roleLabel === "CLI / SPARMV" ? roleMap.get("CLI / SPART") : null) ||
          { name: "", mobile: "" };
        singleRow.push(match.name, match.mobile);
      });

      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, singleRow.length).setValues([singleRow]);

      return jsonOut({ ok: true, rowSaved: nextRow, sheetName: sheet.getName() });
    }

    return jsonOut({ ok: false, error: `Unsupported action: ${payload.action}` });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
