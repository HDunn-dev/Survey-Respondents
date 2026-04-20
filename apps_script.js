/**
 * Google Apps Script — Study Response Receiver
 * Harry Dunn · KV6013 Dissertation
 *
 * Setup:
 * 1. Go to script.google.com → New project
 * 2. Paste this entire file
 * 3. Save, then Deploy → New deployment → Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web App URL into study.html → APPS_SCRIPT_URL
 * 5. On first run, authorise the script when prompted
 *
 * The script writes each submission as a row in a Google Sheet.
 * Each question gets its own column for easy analysis.
 */

const SHEET_NAME = 'Responses';

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = getOrCreateSheet();
    writeResponse(sheet, data);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  // Allow a simple GET ping to confirm the script is live
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'live', message: 'Study receiver is running.' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);

    // Build header row
    const headers = ['Timestamp', 'Participant_ID'];

    // Per-question columns
    for (let i = 1; i <= 16; i++) {
      headers.push(
        `Q${String(i).padStart(2,'0')}_Condition`,
        `Q${String(i).padStart(2,'0')}_Answer`,
        `Q${String(i).padStart(2,'0')}_Confidence`,
        `Q${String(i).padStart(2,'0')}_Correct`
      );
    }

    // Summary columns
    headers.push(
      'Total_Correct',
      'SPECTRE_Correct',   'SPECTRE_Total',
      'PHANTOM_Correct',   'PHANTOM_Total',
      'MARATHON_Correct',  'MARATHON_Total',
      'LSB_Correct',       'LSB_Total',
      'CONTROL_Correct',   'CONTROL_Total',
      'Avg_Confidence'
    );

    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  return sheet;
}

function writeResponse(sheet, data) {
  const participantId = Utilities.getUuid().substring(0, 8).toUpperCase();
  const row = [data.timestamp, participantId];

  const responses = data.responses || [];

  // Per-question data
  responses.forEach(r => {
    row.push(
      r.condition  || '',
      r.answer     || '',
      r.confidence || 0,
      r.correct_yn || ''
    );
  });

  // Summary stats
  const conditions = ['SPECTRE', 'PHANTOM', 'MARATHON', 'LSB', 'CONTROL'];
  const totalCorrect = responses.filter(r => r.correct_yn === 'Y').length;
  row.push(totalCorrect);

  conditions.forEach(cond => {
    const condResponses = responses.filter(r => r.condition === cond);
    const condCorrect   = condResponses.filter(r => r.correct_yn === 'Y').length;
    row.push(condCorrect, condResponses.length);
  });

  const avgConf = responses.length > 0
    ? (responses.reduce((s, r) => s + (r.confidence || 0), 0) / responses.length).toFixed(2)
    : 0;
  row.push(avgConf);

  sheet.appendRow(row);
}
