function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Lift Ryde Phone Directory')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function getSheetData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Directory');

    if (!sheet) return [];

    // Preserves string formatting and leading zeros (e.g., extensions/area codes)
    const data = sheet.getDataRange().getDisplayValues();
    if (data.length < 2) return [];

    const headers = data.shift().map(header => String(header).trim());

    return data
      .filter(row => row.some(cell => String(cell).trim() !== '')) // Skip blank rows
      .map(row => {
        let obj = {};
        headers.forEach((header, index) => {
          obj[header] = row[index] ? String(row[index]).trim() : '';
        });
        return obj;
      });
  } catch (error) {
    throw new Error('Failed to retrieve directory data: ' + error.message);
  }
}
