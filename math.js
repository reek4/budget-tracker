// updateDashboard(): updates the dashboard by calculating net profit
// also triggers graph regeneration

function updateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('Dashboard');
  
  // gets income and expense amounts from column D of the Income and Expense sheets
  const incomeVals = ss.getSheetByName('Income').getRange('D2:D').getValues().flat().filter(Number);
  const expenseVals = ss.getSheetByName('Expenses').getRange('D2:D').getValues().flat().filter(Number);

  // calculates net fixed profits (netFixed = total income - total expenses)
  const netFixed = incomeVals.reduce((a, b) => a + b, 0) - expenseVals.reduce((a, b) => a + b, 0);
  dash.getRange('B4').setValue(netFixed).setNumberFormat('$0.00');

  updateDashboardTotals();
  
  // refresh charts
  calculateSavingsAmount();
  generateGraphs();
}

// updateDashboardTotals(): recalculates total income/expenses and net profit
// updates cells based on category and frequency filters in the Dashboard

function updateDashboardTotals() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('Dashboard');

  const income = ss.getSheetByName('Income').getRange('A2:F').getValues().filter(r => r[0]);
  const expenses = ss.getSheetByName('Expenses').getRange('A2:F').getValues().filter(r => r[0]);

  // read selected filters from dashboard
  const selectedCat = dash.getRange('B2').getValue();
  const selectedFreq = dash.getRange('B3').getValue();

  // helper function to allow All to pass through, or match the category and frequency of the data
  const filter = (row, catCol, freqCol) => {
    const catMatch = (selectedCat === "All" || row[catCol] === selectedCat);
    const freqMatch = (selectedFreq === "All" || row[freqCol] === selectedFreq);
    return catMatch && freqMatch;
  };

  // sums up totals by selected filters
  const incomeTotal = income.filter(row => filter(row, 2, 1)).reduce((sum, r) => sum + (parseFloat(r[3]) || 0), 0);
  const expenseTotal = expenses.filter(row => filter(row, 2, 1)).reduce((sum, r) => sum + (parseFloat(r[3]) || 0), 0);
  const net = incomeTotal - expenseTotal;

  // inputs results to the dashboard
  dash.getRange('B5').setValue(incomeTotal).setNumberFormat('$0.00');
  dash.getRange('B6').setValue(expenseTotal).setNumberFormat('$0.00');
  dash.getRange('B7').setValue(net).setNumberFormat('$0.00');
}

// calculateSavingsAmount(): reads savings % from B8, computes recommended savings from fixed profit,
// and displays it in cell B9.

function calculateSavingsAmount() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('Dashboard');

  const savingsPercent = dash.getRange('B8').getValue(); // Get the savings percentage from B8
  const incomeVals = ss.getSheetByName('Income').getRange('D2:D').getValues().flat().filter(Number); // Get income values
  const totalIncome = incomeVals.reduce((a, b) => a + b, 0); // Sum all income values

  const fixedProfit = dash.getRange('B4').getValue();
  
  const savingsAmount = (savingsPercent / 100) * fixedProfit; // Calculate savings amount

  // Display the recommended savings amount on the Dashboard
  dash.getRange('A9').setValue('Recommended Savings Amount:');
  dash.getRange('B9').setValue(savingsAmount).setNumberFormat('$0.00');
  
  return totalIncome, savingsAmount; // Return the total income and savings amount for later use
}

// createAutoRefreshTrigger(): creates a time-based trigger
// automatically refreshes charts and graphs every 15 minutes
function createAutoRefreshTrigger() {
  ScriptApp.newTrigger('generateGraphs')
    .timeBased()
    .everyMinutes(15)
    .create();
}

// getWeekString(): organizes weekly data in graphs, converts the date into a string "YYYY - Week#"
function getWeekString(date) {
  const jan1 = new Date(date.getFullYear(), 0, 1);
  const diff = Math.floor((date - jan1) / (1000 * 60 * 60 * 24));
  
  const week = Math.ceil((diff + jan1.getDay() + 1) / 7);

  const weekString = `${date.getFullYear()} - W${week}`

  return weekString;
}
