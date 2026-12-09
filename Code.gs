/**
 * Excel to Google Sheets Converter
 * Converts an uploaded Excel workbook (or a downloadable file URL / Google Drive file)
 * and replaces the contents of a selected Google Sheets master spreadsheet.
 *
 * REQUIRED SETUP:
 * 1. In Apps Script, Services (+) -> add "Drive API" (Advanced Google service).
 * 2. In the linked Google Cloud project, ensure Google Drive API is enabled.
 * 3. Deploy as Web app. Execute as: Me. Access: choose the appropriate audience.
 */

const APP_NAME = 'Excel to Google Sheets Converter';
const GOOGLE_SHEETS_MIME = 'application/vnd.google-apps.spreadsheet';
const EXCEL_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_NAME)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Receives a local file selected in the browser. The file picker also displays
 * USB drives and external disks connected to the computer.
 */
function importUploadedExcel(dataUrl, fileName, targetSpreadsheetId) {
  validateTargetId_(targetSpreadsheetId);
  if (!dataUrl || !fileName) throw new Error('Please select an Excel file.');
  const match = String(dataUrl).match(/^data:([^;,]+)?;base64,([\s\S]+)$/);
  if (!match) throw new Error('The selected file could not be read by the browser.');

  const mime = match[1] || EXCEL_MIME;
  const bytes = Utilities.base64Decode(match[2]);
  const blob = Utilities.newBlob(bytes, mime, fileName);
  return convertAndReplace_(blob, fileName, targetSpreadsheetId);
}

/**
 * Imports a Google Drive file ID/URL, or a public/direct-download URL.
 * Private OneDrive/Dropbox links generally require provider OAuth/API setup;
 * see README.
 */
function importFromLink(source, targetSpreadsheetId) {
  validateTargetId_(targetSpreadsheetId);
  if (!source) throw new Error('Enter a Google Drive file link/ID or a direct download URL.');

  const driveId = extractGoogleDriveId_(source);
  let blob;
  let fileName = 'Imported workbook.xlsx';

  if (driveId) {
    const file = DriveApp.getFileById(driveId);
    fileName = file.getName();
    blob = file.getBlob();
  } else {
    const response = UrlFetchApp.fetch(source, {
      followRedirects: true,
      muteHttpExceptions: true
    });
    const status = response.getResponseCode();
    if (status < 200 || status >= 300) {
      throw new Error('The link could not be downloaded (HTTP ' + status +
        '). Use a direct-download/public link, or select the file from your computer.');
    }
    blob = response.getBlob();
    const headers = response.getAllHeaders();
    const disposition = headers['Content-Disposition'] || headers['content-disposition'];
    if (disposition) {
      const nameMatch = String(disposition).match(/filename\*?=(?:UTF-8''|["']?)([^"';]+)/i);
      if (nameMatch) fileName = decodeURIComponent(nameMatch[1].replace(/["']/g, ''));
    }
    if (fileName === 'Imported workbook.xlsx') {
      const urlPart = source.split('?')[0].split('/').pop();
      if (urlPart && urlPart.indexOf('.') >= 0) fileName = decodeURIComponent(urlPart);
    }
    if (!/\.xlsx?$/i.test(fileName)) fileName += '.xlsx';
    blob.setName(fileName);
  }

  return convertAndReplace_(blob, fileName, targetSpreadsheetId);
}

function convertAndReplace_(excelBlob, fileName, targetSpreadsheetId) {
  let convertedFileId = null;
  try {
    // Drive API performs Google's native Excel-to-Sheets conversion.
    const resource = {
      name: 'TEMP_CONVERT_' + new Date().getTime() + '_' + fileName.replace(/\.[^.]+$/, ''),
      mimeType: GOOGLE_SHEETS_MIME
    };
    const converted = Drive.Files.create(resource, excelBlob, { fields: 'id,name,mimeType' });
    convertedFileId = converted.id;

    const sourceBook = SpreadsheetApp.openById(convertedFileId);
    const targetBook = SpreadsheetApp.openById(targetSpreadsheetId);

    if (sourceBook.getId() === targetBook.getId()) {
      throw new Error('The source and destination spreadsheets must be different.');
    }

    const sourceSheets = sourceBook.getSheets();
    if (!sourceSheets.length) throw new Error('The Excel workbook contains no worksheets.');

    // Copy all imported sheets first under temporary names. This allows the
    // existing master tabs to remain intact if copying fails part-way through.
    const copied = [];
    sourceSheets.forEach((sourceSheet, index) => {
      const copy = sourceSheet.copyTo(targetBook);
      const tempName = '__IMPORT_TEMP_' + (index + 1) + '_' + new Date().getTime();
      copy.setName(tempName);
      copied.push({ sheet: copy, finalName: sourceSheet.getName() });
    });

    // Remove old master tabs only after all new tabs have copied successfully.
    targetBook.getSheets().forEach(sheet => {
      if (copied.every(item => item.sheet.getSheetId() !== sheet.getSheetId())) {
        targetBook.deleteSheet(sheet);
      }
    });

    // Restore the original worksheet names.
    copied.forEach(item => item.sheet.setName(item.finalName));

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'Conversion completed. The master Google Sheet has been replaced.',
      spreadsheetName: targetBook.getName(),
      spreadsheetUrl: targetBook.getUrl(),
      sheetCount: copied.length,
      sheetNames: copied.map(item => item.finalName)
    };
  } finally {
    // Keep Drive tidy: remove the temporary converted workbook.
    if (convertedFileId) {
      try { DriveApp.getFileById(convertedFileId).setTrashed(true); } catch (e) {}
    }
  }
}

function validateTargetId_(id) {
  if (!id) throw new Error('Enter a valid destination Google Sheets URL or spreadsheet ID.');
  const clean = String(id).trim();
  // Accept either a raw ID or a full Google Sheets URL.
  const extracted = extractGoogleDriveId_(clean);
  const finalId = extracted || clean;
  if (!/^[a-zA-Z0-9_-]{20,}$/.test(finalId)) {
    throw new Error('Enter a valid destination Google Sheets URL or spreadsheet ID.');
  }
  try {
    SpreadsheetApp.openById(finalId);
  } catch (e) {
    throw new Error('The destination spreadsheet could not be opened. Check its ID and make sure the deploying Google account has edit access.');
  }
}

function extractGoogleDriveId_(value) {
  const text = String(value).trim();
  if (/^[a-zA-Z0-9_-]{20,}$/.test(text)) return text;
  const patterns = [
    /\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/,
    /\/file\/d\/([a-zA-Z0-9_-]+)/,
    /[?&]id=([a-zA-Z0-9_-]+)/
  ];
  for (const pattern of patterns) {
    const match = text.match(pattern);
    if (match) return match[1];
  }
  return null;
}
