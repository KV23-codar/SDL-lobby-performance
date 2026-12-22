const CADRE_SHEET_NAME = "CADRE";
const CADRE_RANGE = "A1:E33";

const TARGET_SPREADSHEET_NAME = "Lobby Performance";
const TARGET_DATA_SHEET_NAME = "data";
const GLANCE_SHEET_NAME = "GLANCE";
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
      if (allValues[i].some((cell) => String(cell || "").trim() !== "")) {
        lastNonEmptyRow = allValues[i];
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
      sheetName: TARGET_DATA_SHEET_NAME,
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
  const ownerPin = props.getProperty("OWNER_PIN") || "1234";
  const icShiftPin = props.getProperty("IC_CC_SHIFT_PIN") || "2222";
  const icLongPin = props.getProperty("IC_CC_LONG_PIN") || "3333";

  const pin = String(auth.pin || "").trim();
  const name = String(auth.name || "").trim().toUpperCase();

  if (role === "OWNER") {
    if (pin !== ownerPin) throw new Error("Invalid OWNER PIN.");
    return;
  }

  const expectedPin = role === "I/C CC - SHIFT" ? icShiftPin : icLongPin;
  if (pin !== expectedPin) throw new Error("Invalid I/C CC PIN.");

  const lastRow = dataSheet.getLastRow();
  if (lastRow >= 2) {
    const rowVals = dataSheet.getRange(lastRow, 1, 1, 3 + EXPECTED_ROLES.length * 2).getDisplayValues()[0];
    const roleIndex = role === "I/C CC - SHIFT" ? 10 : 11;
    const sheetDutyName = String(rowVals[3 + roleIndex * 2] || "").trim().toUpperCase();
    if (!sheetDutyName || sheetDutyName !== name) {
      throw new Error(`Unauthorized: Name mismatch for ${role}.`);
    }
  }
}

function normalizeColor(hexOrColor, fallbackHex) {
  const c = String(hexOrColor || "").trim().toLowerCase();
  return (!c || c === "transparent" || c === "#00000000" || c === "none") ? (fallbackHex || "") : c;
}

function getGlanceFormattedA1ToD() {
  const targetSS = getTargetSpreadsheet();
  const glanceSheet = getSheetCaseInsensitive(targetSS, GLANCE_SHEET_NAME);
  if (!glanceSheet) throw new Error(`Sheet "${GLANCE_SHEET_NAME}" not found.`);

  const lastRow = Math.max(glanceSheet.getLastRow(), 1);
  const range = glanceSheet.getRange(1, 1, lastRow, 4);
  const displayValues = range.getDisplayValues();
  const rawBackgrounds = range.getBackgrounds();
  const rawFontColors = range.getFontColors();
  const rawFontWeights = range.getFontWeights();
  const rawFontSizes = range.getFontSizes();
  const rawHAligns = range.getHorizontalAlignments();
  const rawVAligns = range.getVerticalAlignments();

  const skipCells = new Set();
  const mergeSpanMap = new Map();

  range.getMergedRanges().forEach((mRange) => {
    const r0 = mRange.getRow() - 1;
    const c0 = mRange.getColumn() - 1;
    const numRows = mRange.getNumRows();
    const numCols = mRange.getNumColumns();
    for (let r = r0; r < r0 + numRows; r++) {
      for (let c = c0; c < c0 + numCols; c++) {
        if (!(r === r0 && c === c0)) skipCells.add(`${r},${c}`);
      }
    }
    mergeSpanMap.set(`${r0},${c0}`, { rowSpan: numRows, colSpan: numCols });
  });

  const activeRowIndices = [];
  for (let r = 0; r < lastRow; r++) {
    const hasText = displayValues[r].some((v) => String(v || "").trim() !== "");
    const hasMerge = [0, 1, 2, 3].some((c) => skipCells.has(`${r},${c}`) || mergeSpanMap.has(`${r},${c}`));
    if (hasText || hasMerge) activeRowIndices.push(r);
  }

  return {
    activeRowIndices, displayValues, backgrounds: rawBackgrounds, fontColors: rawFontColors,
    fontWeights: rawFontWeights, fontSizes: rawFontSizes, hAligns: rawHAligns, vAligns: rawVAligns,
    skipCells, mergeSpanMap
  };
}

function buildPrPdfBase64(glanceInfo, customDate, customShift) {
  const tz = Session.getScriptTimeZone() || "Asia/Kolkata";
  const stamp = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd_HHmm");
  const fileName = `AT_A_GLANCE_${stamp}.pdf`;

  const formatCellHtml = (str) => String(str || "").replace(/\r\n/g, "\n").split("\n")
    .map((line) => line.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")).join("<br>");

  const bodyRowsHtml = (glanceInfo.activeRowIndices || []).map((r) => {
    let rowCellsHtml = "";
    for (let c = 0; c < 4; c++) {
      if (glanceInfo.skipCells.has(`${r},${c}`)) continue;
      const m = glanceInfo.mergeSpanMap.get(`${r},${c}`);
      const spanAttr = `${m && m.colSpan > 1 ? ` colspan="${m.colSpan}"` : ""}${m && m.rowSpan > 1 ? ` rowspan="${m.rowSpan}"` : ""}`;
      const bg = normalizeColor(glanceInfo.backgrounds[r][c], "#ffffff");
      const fg = normalizeColor(glanceInfo.fontColors[r][c], "#0f172a");
      const weight = glanceInfo.fontWeights[r][c] === "bold" ? "700" : "400";
      const align = glanceInfo.hAligns[r][c] || (c === 0 ? "center" : "left");
      rowCellsHtml += `<td${spanAttr} style="background-color:${bg};color:${fg};font-weight:${weight};text-align:${align};">${formatCellHtml(glanceInfo.displayValues[r][c])}</td>`;
    }
    return `<tr>${rowCellsHtml}</tr>`;
  }).join("");

  const htmlContent = `<!DOCTYPE html><html><head><meta charset="UTF-8"><style>@page{size:A4 portrait;margin:8mm;}table{width:100%;table-layout:fixed;border-collapse:collapse;}td{border:1px solid #334155;padding:3.5px 6px;font-size:10px;}</style></head><body><table><tbody>${bodyRowsHtml}</tbody></table></body></html>`;
  const pdfBlob = Utilities.newBlob(htmlContent, "text/html", "glance.html").getAs("application/pdf").setName(fileName);
  return { fileName, pdfBase64: Utilities.base64Encode(pdfBlob.getBytes()), rowCount: glanceInfo.activeRowIndices.length };
}

function doGet(e) {
  const params = e?.parameter || {};
  if (params.action === "glancePdf") {
    try {
      const pdfResult = buildPrPdfBase64(getGlanceFormattedA1ToD(), params.date || "", params.shift || "");
      return ContentService.createTextOutput(JSON.stringify({ ok: true, ...pdfResult })).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  try {
    const ss = getTargetSpreadsheet();
    const sheet = getSheetCaseInsensitive(ss, CADRE_SHEET_NAME);
    if (!sheet) return ContentService.createTextOutput(JSON.stringify({ ok: false, error: `Sheet "${CADRE_SHEET_NAME}" not found.` })).setMimeType(ContentService.MimeType.JSON);

    const fullRangeData = sheet.getRange(CADRE_RANGE).getDisplayValues();
    return ContentService.createTextOutput(JSON.stringify({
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
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    if (!e?.postData?.contents) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Empty POST payload." })).setMimeType(ContentService.MimeType.JSON);
    }

    const payload = JSON.parse(e.postData.contents);
    if (payload.action === "shiftChange") {
      const ss = getTargetSpreadsheet();
      const sheetName = payload.sheetName || TARGET_DATA_SHEET_NAME;
      const sheet = getSheetCaseInsensitive(ss, sheetName);
      if (!sheet) return ContentService.createTextOutput(JSON.stringify({ ok: false, error: `Sheet "${sheetName}" not found.` })).setMimeType(ContentService.MimeType.JSON);

      verifyShiftChangeAuth(payload.auth, sheet);

      const roleMap = new Map();
      (Array.isArray(payload.staff) ? payload.staff : []).forEach((item) => {
        const key = String(item.role || "").trim().toUpperCase();
        if (key) roleMap.set(key, { name: String(item.name || "").trim().toUpperCase(), mobile: String(item.mobile || "").trim() });
      });

      const singleRow = [new Date(), String(payload.date || "").trim(), String(payload.shift || "").trim()];
      EXPECTED_ROLES.forEach((roleLabel) => {
        const match = roleMap.get(roleLabel.toUpperCase()) || (roleLabel === "CLI / SPARMV" ? roleMap.get("CLI / SPART") : null) || { name: "", mobile: "" };
        singleRow.push(match.name, match.mobile);
      });

      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, singleRow.length).setValues([singleRow]);

      return ContentService.createTextOutput(JSON.stringify({ ok: true, rowSaved: nextRow })).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: `Unsupported action: ${payload.action}` })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}