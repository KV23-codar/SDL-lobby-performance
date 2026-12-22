const SHEET_NAME = 'Glance';
const RANGES = {
  facilities: 'A5:D20',
  maintenance: 'A23:D27',
  waitingRoom: 'A30:D47',
  monthNov: 'A50:D65',
  baCalibration: 'A68:D74',
  quarter: 'A77:D82',
  pooling: 'A85:D89'
};

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      return jsonResponse({
        ok: false,
        error: `Sheet "${SHEET_NAME}" nahi mili.`
      });
    }

    return jsonResponse({
      ok: true,
      sheet: SHEET_NAME,
      date: (e && e.parameter && e.parameter.date) || '',
      shift: (e && e.parameter && e.parameter.shift) || '',
      facilitiesRows: sheet.getRange(RANGES.facilities).getDisplayValues(),
      maintenanceRows: sheet.getRange(RANGES.maintenance).getDisplayValues(),
      waitingRoomRows: sheet.getRange(RANGES.waitingRoom).getDisplayValues(),
      monthNovRows: sheet.getRange(RANGES.monthNov).getDisplayValues(),
      baCalibrationRows: sheet.getRange(RANGES.baCalibration).getDisplayValues(),
      quarterRows: sheet.getRange(RANGES.quarter).getDisplayValues(),
      poolingRows: sheet.getRange(RANGES.pooling).getDisplayValues()
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err.message
    });
  }
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}