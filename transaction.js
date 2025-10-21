// importCSV(): parses the provided CSV text, normalizes headers, splits rows into Income/Expenses
// appends them to the respective sheets, and refreshes the Dashboard and graphs
// returns a summary string indicating how many transactions were imported

function importCSV(contents) {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();

  const incSheet  = ss.getSheetByName('Income');
  const expSheet  = ss.getSheetByName('Expenses');

  const tz        = Session.getScriptTimeZone();

  // ensuring header rows are capitalized and styled correctly
  const headerRow = [['Description','Frequency','Category','Amount','Date','Notes']];

  incSheet.getRange('A1:F1').setValues(headerRow).setBackground('#6fa8dc').setFontWeight('bold');
  expSheet.getRange('A1:F1').setValues(headerRow).setBackground('#6fa8dc').setFontWeight('bold');

  // parse the CSV text into rows
  const rows = Utilities.parseCsv(contents);

  if (!rows || rows.length < 2) {
    return 'No data found in CSV.';
  }

  // locating the columns by header names
  const headers = rows[0].map(h => (h||'').toString().trim().toLowerCase());

  const colDate = headers.indexOf('date');
  const colAmount = headers.indexOf('amount');
  const colCategory = headers.indexOf('category');
  const colFrequency = headers.indexOf('frequency');
  const colDescription = headers.indexOf('description');
  const colNotes = headers.indexOf('notes');

  // making sure the CSV has at least dates, amounts, and descriptions
  if (colDate < 0 || colAmount < 0 || colDescription < 0) {
    throw new Error('CSV missing required columns: Date, Amount, or Description');
  }

  // getting valid lists from the Information sheet
  const validCats  = getCategories();
  const validFreqs = getFrequencies();

  // making values lowercase to match and stripping non-letters for the category and frequency lists
  const normalize = s => (s||'').toString().toLowerCase().replace(/[^a-z]/g, '');

  const catsNorm  = validCats .map(normalize);
  const freqsNorm = validFreqs.map(normalize);

  // building two separate arrays for the income and expenses lists
  const incData = [];
  const expData = [];

  let importedCount = 0;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];

    // pull raw values
    const rawDate  = r[colDate];
    const rawAmt   = r[colAmount];
    const rawDesc  = (r[colDescription] || '').toString().trim();

    if (!rawDate || !rawAmt || !rawDesc) {
      continue;
    }

    // parse amount
    const amt = parseFloat(rawAmt.toString().replace(/[^0-9.\-]/g,'')) || 0;
    if (amt === 0) {
      continue;
    }

    // normalize & match category
    const rawCat     = colCategory  >= 0 ? r[colCategory]  : '';

    const catNormVal = normalize(rawCat);
    const ci         = catsNorm.indexOf(catNormVal);

    const category   = ci > -1 ? validCats[ci] : 'Other';

    // normalize & match frequency
    const rawFreq     = colFrequency  >= 0 ? r[colFrequency]  : '';

    const freqNormVal = normalize(rawFreq);
    const fi          = freqsNorm.indexOf(freqNormVal);

    const frequency   = fi > -1 ? validFreqs[fi] : 'Fixed';

    // optional notes
    const notes = colNotes >= 0 ? (r[colNotes]||'').toString().trim() : '';

    // format date
    const dateObj = new Date(rawDate);
    const dateFmt = isNaN(dateObj) ? rawDate.toString().trim() : Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd');

    // row order: [Description, Frequency, Category, Amount, Date, Notes]
    const outRow = [
      rawDesc,
      frequency,
      category,
      Math.abs(amt),
      dateFmt,
      notes || 'Imported'
    ];

    if (amt > 0) {
      incData.push(outRow);
    }
    else {
      expData.push(outRow);
    }

    importedCount++;
  }

  // append to the income sheet
  if (incData.length) {
    const start = Math.max(incSheet.getLastRow(), 1) + 1;

    incSheet.getRange(start, 1, incData.length, incData[0].length).setValues(incData);
  }

  // append to the expenses sheet
  if (expData.length) {
    const start = Math.max(expSheet.getLastRow(), 1) + 1;

    expSheet.getRange(start, 1, expData.length, expData[0].length).setValues(expData);
  }

  // refresh dashboard and charts
  updateDashboard();
  generateGraphs();

  return `Imported ${importedCount} transactions.`;
}

// processTransaction(): takes the transaction from the transactionManager and adds data to the corresponding sheet
// refreshes Dashboard and regenerates graphs

function processTransaction(data) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(data.type === 'income' ? 'Income' : 'Expenses');

  // add transaction data as a new row
  sheet.appendRow([
    data.description,
    data.frequency,
    data.category,
    parseFloat(data.amount),
    data.date,
    data.notes || ''
  ]);

  // recalculate dashbaord and update Graphs sheet
  updateDashboard();
  generateGraphs();

  return 'Transaction recorded successfully!';
}

// getAllTransactions(): returns a list of all transactions from the Income/Expenses sheets

function getAllTransactions(type) {
  const sheet = SpreadsheetApp.getActive().getSheetByName((type.toLowerCase() === 'income') ? 'Income' : 'Expenses');

  // Grab all rows except the header
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getDisplayValues();

  // map them into a client-compatible format
  return rows.map((r, i) => ({ row: i + 2, values: r }));
}

// updateTransaction(): updates an existing transaction row with updated values

function updateTransaction (type, row, newData) {
  const sheetName = type.toLowerCase() === 'income' ? 'Income' : 'Expenses';
  const sheet = SpreadsheetApp.getActive().getSheetByName(sheetName);

  // overwrite row with new values
  sheet.getRange(row, 1, 1, 6).setValues([[
    newData.description,
    newData.frequency,
    newData.category,
    parseFloat(newData.amount),
    newData.date,
    newData.notes || ''
  ]]);

  // refresh totals and update graphs
  updateDashboard();
  generateGraphs();
}

// deleteTransactions(): deletes a transaction from selected row in specific sheet

function deleteTransaction(type, row) {
  const sheetName = type.toLowerCase() === 'income' ? 'Income' : 'Expenses';
  const sheet = SpreadsheetApp.getActive().getSheetByName(sheetName);

  // remove row
  sheet.deleteRow(row);

  // update dashboard and regenerates graphs 
  updateDashboard();
  generateGraphs();
}

// fetchTransactionTable(): builds and returns an HTML table string containing all transactions
// for the sidebar editor, complete with input fields and Save/Delete buttons

function fetchTransactionTable(type) {
  // pull the raw data
  const txns = getAllTransactions(type);
  // start the table
  let html = '<table style="width:100%;border-collapse:collapse;">'
           + '<thead><tr>'
           + '<th style="border:1px solid #ccc;padding:6px">#</th>'
           + '<th style="border:1px solid #ccc;padding:6px">Description</th>'
           + '<th style="border:1px solid #ccc;padding:6px">Frequency</th>'
           + '<th style="border:1px solid #ccc;padding:6px">Category</th>'
           + '<th style="border:1px solid #ccc;padding:6px">Amount</th>'
           + '<th style="border:1px solid #ccc;padding:6px">Date</th>'
           + '<th style="border:1px solid #ccc;padding:6px">Notes</th>'
           + '<th style="border:1px solid #ccc;padding:6px">Actions</th>'
           + '</tr></thead><tbody>';

  if (!txns.length) {
    html += '<tr><td colspan="8" style="text-align:center;padding:10px;font-style:italic">' + 'No transactions to show.</td></tr>';
  } else {
    txns.forEach(r => {
      html += `<tr data-row="${r.row}">`
           + `<td style="border:1px solid #ccc;padding:6px">${r.row}</td>`
           + `<td style="border:1px solid #ccc;padding:6px">`
           +   `<input style="width:100%;box-sizing:border-box" ` 
           +     `value="${r.values[0]||''}"></td>`
           + `<td style="border:1px solid #ccc;padding:6px">`
           +   `<input style="width:100%;box-sizing:border-box" `
           +     `value="${r.values[1]||''}"></td>`
           + `<td style="border:1px solid #ccc;padding:6px">`
           +   `<input style="width:100%;box-sizing:border-box" `
           +     `value="${r.values[2]||''}"></td>`
           + `<td style="border:1px solid #ccc;padding:6px">`
           +   `<input style="width:100%;box-sizing:border-box" `
           +     `value="${r.values[3]||''}"></td>`
           + `<td style="border:1px solid #ccc;padding:6px">`
           +   `<input type="date" style="width:100%;box-sizing:border-box" `
           +     `value="${r.values[4]||''}"></td>`
           + `<td style="border:1px solid #ccc;padding:6px">`
           +   `<input style="width:100%;box-sizing:border-box" `
           +     `value="${r.values[5]||''}"></td>`
           + `<td style="border:1px solid #ccc;padding:6px">`
           +   `<button class="save">Save</button>`
           +   `<button class="del">Delete</button>`
           + `</td></tr>`;
    });
  }

  html += '</tbody></table>';

  return html;
}