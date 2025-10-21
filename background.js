// hideUnusedColumns(): hides all columns after specified column number to clean up the sheets

function hideUnusedColumns(sheet, maxCol = 5) {
  const totalCols = sheet.getMaxColumns();

  if (totalCols > maxCol) {
    sheet.hideColumns(maxCol + 1, totalCols - maxCol);
  }
}

// setupSheets(): initializes all sheets for the Budget Tracker, removes the default Google Sheet (Sheet 1)
// creates sheets if they are not found, sets up formatting and calls
// also used to clear existing data

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // checks if budget tracker sheets are present and if so, clears existing data
  const sheetNames = ['Dashboard', 'Income', 'Expenses', 'Information', 'Stocks'];

  sheetNames.forEach(name => {
    let sheet = ss.getSheetByName(name);

    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    else {
      ss.deleteSheet(sheet);
      sheet = ss.insertSheet(name);
    }
  });

  // removes helper sheet if present
  const helper = ss.getSheetByName('Dashboard_ChartData');
  if (helper) {
    ss.deleteSheet(helper);
  }

  // removes default sheet
  const sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1) {
    ss.deleteSheet(sheet1);
  }

  // configures and populates each sheet
  setupInformation();
  setupDashboard();
  setupIncomeExpenses();
  setupStocks();

  // configures dropdowns for each sheet
  setDropdowns();

  // updates dashboard information
  updateDashboard();
  showDirections();
}

// setupDashboard(): sets up the dashboard sheet with layout and dropdowns
// configures titles, labels, and filters

function setupDashboard() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard');
  dash.clear();

  // ensure enough columns are present
  if (dash.getMaxColumns() < 10) {
    dash.insertColumnsAfter(dash.getMaxColumns(), 10 - dash.getMaxColumns());
  }

  // title styling
  dash.getRange('A1:B1').merge().setValue('Budget Tracker').setFontSize(20).setHorizontalAlignment('center').setBackground('#6fa8dc');

  // label styling for column A
  dash.getRange('A2').setValue('Category Filter:');
  dash.getRange('A3').setValue('Frequency Filter:');
  dash.getRange('A4').setValue('Net Profit (Fixed):');
  dash.getRange('A5').setValue('Total Income:');
  dash.getRange('A6').setValue('Total Expenses:');
  dash.getRange('A7').setValue('Net Profit (Filtered):');
  dash.getRange('A8').setValue('Savings %:');

  // sets defualt savings percentage as 10%
  dash.getRange('B8').setValue(10);

  // setting filter dropdowns (sets initial filter option as All for frequency and category filters)
  const info = ss.getSheetByName('Information');
  const cats = info.getRange('A2:A' + info.getLastRow()).getValues().flat().filter(String);
  const freqs = info.getRange('B2:B' + info.getLastRow()).getValues().flat().filter(String);

  cats.unshift('All');
  freqs.unshift('All');

  dash.getRange('B2').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(cats).setAllowInvalid(false).build()).setValue('All');
  dash.getRange('B3').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(freqs).setAllowInvalid(false).build()).setValue('All');

  // chart selector options for dropdown (sets initial chart as Net Profit Trend)
  dash.getRange('A10').setValue('Chart Type:');

  const chartTypes = ['Frequency Breakdown','Category Comparison','Monthly Trend','Expenses Pie Chart','Net Profit Trend','Weekly Expenses Analysis','Savings vs Expenses'];

  dash.getRange('B10').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(chartTypes).setAllowInvalid(false).build()).setValue('Net Profit Trend');

  // resize sheet columns and rows
  dash.setColumnWidths(1,6,140);
  dash.setRowHeights(1,dash.getMaxRows(),30);

  // draw initial graphs and update dashboard information
  generateGraphs();
  updateDashboard();

  // hide unused columns and rows
  hideUnusedColumns(dash, 2);

  const max = dash.getMaxRows();
  if (max > 10) {
    dash.deleteRows(11, max - 10);
  }
}

// setupIncomeExpenses(): sets headers for Income and Expenses sheets and sets sheet formats
// hides unused columns beyond row F

function setupIncomeExpenses() {
  ['Income', 'Expenses'].forEach(s => {
    const sheet = SpreadsheetApp.getActive().getSheetByName(s);

    // title styling
    sheet.getRange('A1:F1').setValues([["Description","Frequency","Category","Amount","Date","Notes"]]).setBackground('#6fa8dc').setFontWeight('bold');

    sheet.getRange('D2:D').setNumberFormat('$#,##0.00');

    // resize sheet columns and rows
    sheet.setColumnWidths(1, 6, 140);
    sheet.setRowHeights(1, sheet.getMaxRows(), 30);
    
    // hides columns beyond column F
    hideUnusedColumns(sheet, 6);
  });
}

// setupInformation(): sets headers for the Information sheet
// populates sheet with default categories and frequencies, also applies formatting
function setupInformation() {
  const info = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Information');
  
  // title styling
  info.getRange('A1:B1').setValues([["Categories", "Frequency"]]).setBackground('#6fa8dc').setFontWeight('bold');

  // sets default values
  info.getRange('A2:A9').setValues([["Meals"],["Rent"],["Savings"],["Utilities"],["Debt"],["Household"],["Wages"],["Other"]]);
  info.getRange('B2:B8').setValues([["Hourly"],["Daily"],["Weekly"],["Bi-Weekly"],["Monthly"],["Yearly"],["Fixed"]]);

  // resize sheet columns and rows
  info.setColumnWidths(1, 6, 140);
  info.setRowHeights(1, info.getMaxRows(), 30);

  // hides columns beyond column C
  hideUnusedColumns(info, 2);
}

// setupStocks(): configures the Stocks sheet header row, column widths, number formats,
// and hides any columns beyond F

function setupStocks() {
  const stocks = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Stocks') || SpreadsheetApp.getActiveSpreadsheet().insertSheet('Stocks');

  stocks.clear();

  // title styling
  stocks.getRange('A1:F1').setValues([['Ticker','Amount','Value at Buy (Avg)','Current Value','Loss/Gain per Stock','Total Loss/Gain']]).setBackground('#6fa8dc').setFontWeight('bold');

  // setting formatting for values
  stocks.getRange('B2:B').setNumberFormat('0.00');
  stocks.getRange('C2:C').setNumberFormat('$0.00');
  stocks.getRange('D2:D').setNumberFormat('$0.00');
  stocks.getRange('E2:E').setNumberFormat('$0.00');
  stocks.getRange('F2:F').setNumberFormat('$0.00');

  // resize sheet columns and rows
  stocks.setColumnWidths(1, 6, 150);
  stocks.setRowHeights(1, stocks.getMaxRows(), 30);

  // hide any extra columns
  hideUnusedColumns(stocks, 6);
}