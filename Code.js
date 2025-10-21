// onInstall(): initializing function that sets up the sheets and creates the UI function
// automatically creates and opens the sheets
// triggers when the script is installed for the first time

function onInstall(e) {
  onOpen(e);
  setupSheets();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('Dashboard');
  if (dash) {
    ss.setActiveSheet(dash);
  }
}

// onOpen(): used by onInstall() to set up the UI menu and options
// creates selections to add transactions, edit/remove transactions, and reset the tracker

function onOpen(e) {
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu('Budget Tracker');

  // adding Budget Tracker menu options
  menu.addItem('Enter Transaction', 'showTransactionManager');
  menu.addItem('Edit/Delete Transactions', 'showEditorUI');
  menu.addItem('Manage Stocks', 'showStockManagerUI')
  menu.addToUi();

  const directionsMenu = ui.createMenu('Directions');
  directionsMenu.addItem('View Instructions', 'showDirections');
  directionsMenu.addItem('Savings Help', 'showSavingsHelp');
  directionsMenu.addItem('Reset Tracker', 'onInstall');
  directionsMenu.addToUi();
}

// onEdit(): used to dynamically watch cells that are changed in the Dashboard or Information sheets
// updates the sheet when categories/frequencies are modified or removed
// updates the Dashboard when the filters or chart dropdown are changed

function onEdit(e) {
  // prevents from running when there are no sheets loaded
  if (!e || !e.range) {
    return;
  }

  const sh = e.range.getSheet();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // INFORMATION
  if (sh.getName() === 'Information' && (e.range.getColumn() === 1 || e.range.getColumn() === 2)) {
    setDropdowns();

    const info   = ss.getSheetByName('Information');
    const cats   = info.getRange('A2:A' + info.getLastRow()).getValues().flat().filter(String);
    const freqs  = info.getRange('B2:B' + info.getLastRow()).getValues().flat().filter(String);

    cats.unshift('All');
    freqs.unshift('All');

    const dvCat = SpreadsheetApp.newDataValidation().requireValueInList(cats, true).setAllowInvalid(false).build();
    const dvFreq = SpreadsheetApp.newDataValidation().requireValueInList(freqs, true).setAllowInvalid(false).build();

    const dash = ss.getSheetByName('Dashboard');

    dash.getRange('B2').setDataValidation(dvCat);
    dash.getRange('B3').setDataValidation(dvFreq);

    // prevents fallthrough to the Dashboard changes
    return;
  }

  // DASHBOARD
  if (sh.getName() !== 'Dashboard') {
    return;
  }

  const cell = e.range.getA1Notation();

  // filter change
  if (cell === 'B2' || cell === 'B3') {
    updateDashboardTotals();
    calculateSavingsAmount();
    generateGraphs();
  }
  // savings percentage change
  else if (cell === 'B8') {
    calculateSavingsAmount();
  }
  // chart dropdown change
  else if (cell === 'B10') {
    generateGraphs();
  }
}
