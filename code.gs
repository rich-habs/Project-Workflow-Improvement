
// ============================================================
// ISSUE MANAGER — GOOGLE APPS SCRIPT (Full ID = Event-ID_SubID only)
// ============================================================

const ISSUE_MANAGER_SHEET_NAME = 'Audit Issues';
const NOTIFY_EMAIL = ""; // Your email

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    console.log('Received:', JSON.stringify(data));

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID); // Spreadsheet ID set as global in config file
    const sheet = ss.getSheetByName(ISSUE_MANAGER_SHEET_NAME); // Find the issue intake sheet

    if (!sheet) {
      // Throw an error if the issue intake sheet is not found or does not exist
      return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Sheet not found' })).setMimeType(ContentService.MimeType.JSON);
    }

    let nextRow = sheet.getLastRow() + 1;

    const client = data.client || '';
    const event = data.event || '';
    const idSuffix = data.idSuffix || '';
    const subId = data.subId || '';
    const severity = data.severity || '';
    const title = data.title || '';
    const description = data.description || '';
    const status = data.status || 'Open';
    const trello = data.trello || '';

    const fullId = buildFullId(event, idSuffix, subId); // Pass to function to build full unique ID
    console.log('Row', nextRow, 'Client:', client, 'FullID:', fullId);

    sheet.getRange(nextRow, 1, 1, 10).setValues([[
      client, event, idSuffix, subId, fullId, severity, title, 
      description, status, trello
    ]]);

    return ContentService.createTextOutput(
      JSON.stringify({ status: 'success', row: nextRow, fullId: fullId })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    console.error('Error:', err);
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService.createTextOutput('Issue Manager ready.');
}

function buildFullId(event, idSuffix, subId) {
// Combine validated sub-ID elements into a full, unique issue ID tag
const parts = [event, idSuffix, subId]
    .map(v => String(v || '').trim().toUpperCase())
    .filter(v => v !== '');
  return parts.join('-');
}
