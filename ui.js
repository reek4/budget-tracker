// showTransactionManager(): used by the onOpen() function to setup the Transaction Manager UI
// also sets up the transactionManager.html inside of the Transaction Manger UI

function showTransactionManager() {
  const addhtml = HtmlService.createHtmlOutputFromFile('transactionManager').setWidth(800).setHeight(500);

  SpreadsheetApp.getUi().showModalDialog(addhtml, 'Add Transactions');
}

// showEditorUI(): used by the onOpen() function to setup the Transaction Editor UI
// also sets up the transactionEditor.html inside of the Transaction Edito UI

function showEditorUI() {
  const edithtml = HtmlService.createHtmlOutputFromFile('transactionEditor').setWidth(800).setHeight(500);

  SpreadsheetApp.getUi().showModalDialog(edithtml, 'Edit Transactions');
}

//function showDirections() {
  //const ui = SpreadsheetApp.getUi();
  //const message = 
    //"Welcome to your Budget Tracker!\n\n" +
    //"• Dashboard: View your total income, expenses, and net profit. Use dropdowns to filter.\n" +
    //"• Income: Enter your income entries (description, frequency, category, etc.).\n" +
    //"• Expenses: Log your spending just like income.\n" +
    //"• Information: Customize your budget categories and frequency options.\n\n" +
    //"You can edit any sheet manually. Charts and totals update automatically.\n" + 
    //"For ease of use, utilize the Budget Tracker button at the top to easily input data!";

  //ui.alert("How to Use This Sheet", message, ui.ButtonSet.OK);
//}
function showDirections() {
  const directhtml = HtmlService.createHtmlOutputFromFile('directionsSidebar').setWidth(300);

  SpreadsheetApp.getUi().showSidebar(directhtml);
}

// showStockManagerUI(): used by onOpen() to display stockManager.html

function showStockManagerUI() {
  const stockhtml = HtmlService.createHtmlOutputFromFile('stockManager').setWidth(800).setHeight(500);

  SpreadsheetApp.getUi().showModalDialog(stockhtml, 'Stock Manager');
}

// showSavingsHelp(): menu item that displays a popup UI to assist with the Savings options on the Dashboard

function showSavingsHelp() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    "Savings %",
    "Enter the percent of your income you want to save.\n" +
    "For example, enter '20' to save 20% of your income.",
    ui.ButtonSet.OK
  );
}