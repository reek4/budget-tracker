// addStock(): appends a new stock entry to the Stocks sheet (Ticker, Shares, Buy Price)
// then sets formulas in columns D–F to fetch current price, calculate per-share gain
// and compute total gain. Returns a confirmation string

function addStock(stock) {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const stocks  = ss.getSheetByName('Stocks');

  // appending ticker, shares, and buy price to columns A-C
  stocks.appendRow([ stock.ticker, stock.amount, stock.buyPrice ]);
  const row = stocks.getLastRow();

  // fetches current price via GOOGLEFINANCE
  stocks.getRange(row,4).setFormula(`=IF(A${row}="", "", GOOGLEFINANCE(A${row},"price"))`);

  // calculates per-share gain by subtracting the current price by the buy price
  stocks.getRange(row,5).setFormula(`=IF(D${row}="","", D${row}-C${row})`);

  // caluclates total gain by multiplying per-share gain by the amount of shares bought
  stocks.getRange(row,6).setFormula(`=IF(E${row}="","", E${row}*B${row})`);

  return 'Stock added!';
}

// getAllStocks(): retrieves all stock records (excluding header) from the Stocks sheet
// and returns an array of { row: <sheetRow>, values: <rowArray> } for rendering

function getAllStocks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const stocks = ss.getSheetByName('Stocks');

  const last = stocks.getLastRow();

  if (last < 2) {
    return [];
  }

  // fetching rows below row 1 to the last row
  const rawData = stocks.getRange(2, 1, last - 1, 3).getValues();
  const dispData = stocks.getRange(2, 4, last - 1, 3).getDisplayValues();

  return rawData.map((r, i) => ({
    row: i + 2,
    values: [
      r[0],
      r[1],
      r[2],
      dispData[i][0],
      dispData[i][1]
    ]
  }));
}

// updateStock(): updates an existing stock row with updated values

function updateStock(row, stock) {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const stocks  = ss.getSheetByName('Stocks');

  // updates first three columns with new values
  stocks.getRange(row,1,1,3).setValues([[
    stock.ticker, stock.amount, stock.buyPrice
  ]]);

  // reapply the formulas in D, E, F
  stocks.getRange(row,4).setFormula(`=IF(A${row}="","", GOOGLEFINANCE(A${row},"price"))`);
  stocks.getRange(row,5).setFormula(`=IF(D${row}="","", D${row}-C${row})`);
  stocks.getRange(row,6).setFormula(`=IF(E${row}="","", E${row}*B${row})`);

  return 'Stock updated!';
}

// deleteStock(): deletes the given row from the Stocks sheet and returns a confirmation.
function deleteStock(row) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  stocks = ss.getSheetByName('Stocks')
  stocks.deleteRow(row);

  return 'Stock removed!';
}
