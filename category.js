// setupDropdowns(): applies category and frequency values from the Information sheet
// sets dropdown validation in all other sheets and UIs

function setDropdowns(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const info = ss.getSheetByName('Information');

  // reads categories and frequencies from the Information sheet
  const categories = info.getRange('A2:A' + info.getLastRow()).getValues().flat().filter(String);
  const frequencies = info.getRange('B2:B').getValues().flat().filter(String);

  ['Income','Expenses'].forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);

    // data validation
    const catRule = SpreadsheetApp.newDataValidation().requireValueInList(categories).build();
    const freqRule = SpreadsheetApp.newDataValidation().requireValueInList(frequencies).build();

    // apply validation to frequency and category columns
    sheet.getRange('B2:B100').setDataValidation(freqRule);
    sheet.getRange('C2:C100').setDataValidation(catRule);
  });
}

// getCategories(): returns the list of categories from the Information sheet
function getCategories() {
  const info = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Information');

  // if the sheet doesn't exits, return an empty array
  if (!info) {
    return [];
  }

  // get the category list from the Information sheet
  return info.getRange('A2:A' + info.getLastRow()).getValues().flat().filter(String);
}

// getFrequencies(): returns the list of frewuencies from the Information sheet
function getFrequencies() {
  const info = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Information');

  // if the sheet doesn't exits, return an empty array
  if (!info) {
    return [];
  }

  // get the frequency list from the Information sheet
  return info.getRange('B2:B' + info.getLastRow()).getValues().flat().filter(String);
}