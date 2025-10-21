// generateGraphs(): reads the selected chart type from Dashboard, gathers Income & Expense data,
// constructs the appropriate data table, writes it into a hidden helper sheet,
// builds the chart object, and inserts it onto the Dashboard.

function generateGraphs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('Dashboard');

  // if no Dashboard sheet exists, do nothing
  if (!dash){
    return;
  }

  // read the chart selector dropdown from B10
  const type = dash.getRange('B10').getValue();

  // remove any existing charts
  dash.getCharts().forEach(c => dash.removeChart(c));

  // fetch income and expense rows
  const incRows = ss.getSheetByName('Income').getRange('A2:F').getValues().filter(r => r[0]);
  const expRows = ss.getSheetByName('Expenses').getRange('A2:F').getValues().filter(r => r[0]);

  // helper array for month values
  const monthLabels = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];

  let data = [], chartType, title;

  // switch-case for the chart selection
  switch (type) {
    // 1. FREQUENCY BREAKDOWN BAR CHART: Shows the combined total of every transaction (income + expenses) grouped by frequency
    case 'Frequency Breakdown':
      // counts totals by adding income and expenses by frequency
      data = [['Frequency','Total']];

      const freqTotals = {};

      incRows.concat(expRows).forEach(r => {
        freqTotals[r[1]] = (freqTotals[r[1]]||0) + (parseFloat(r[3])||0);
      });

      Object.entries(freqTotals).forEach(([f,t]) => data.push([f, t]));

      chartType = Charts.ChartType.BAR;

      title = 'Total by Frequency Breakdown';

      break;

    // CATEGORY COMPARISON COLUMN CHART: Pits income vs. expenses side-by-side for each budget category
    case 'Category Comparison':
    // comparing income vs expenses based on the category
      data = [['Category','Income','Expenses']];

      const catMap = {};

      incRows.forEach(r => {
        if (!catMap[r[2]]) {
          catMap[r[2]] = {i:0,e:0};
        }

        catMap[r[2]].i += parseFloat(r[3])||0;
      });

      expRows.forEach(r => {
        if (!catMap[r[2]]) {
          catMap[r[2]] = {i:0,e:0};
        }

        catMap[r[2]].e += parseFloat(r[3])||0;
      });

      Object.entries(catMap).forEach(([c,v]) => data.push([c, v.i, v.e]));

      chartType = Charts.ChartType.COLUMN;

      title = 'Income vs Expenses by Category Comparison';

      break;

    // MONTHLY TREND LINE CHART: Plots two lines—one for total income, one for total expenses—across the months of the year
    case 'Monthly Trend':
      // building monthly income and expense totals
      const mTotals = Array(12).fill(0).map(()=>({i:0,e:0}));

      incRows.forEach(r => {
        const d = new Date(r[4]);

        if (!isNaN(d)) {
          mTotals[d.getMonth()].i += parseFloat(r[3])||0;
        }
      });

      expRows.forEach(r => {
        const d = new Date(r[4]);

        if (!isNaN(d)) {
          mTotals[d.getMonth()].e += parseFloat(r[3])||0;
        }
      });

      // find last month with any data
      let lastM = mTotals.reduce((idx,m,i)=>(m.i||m.e)?i:idx, -1);

      if (lastM < 0) {
        return;
      }

      data = [['Month','Income','Expenses']];

      for (let i = 0; i <= lastM; i++) {
        data.push([monthLabels[i], mTotals[i].i, mTotals[i].e]);
      }

      chartType = Charts.ChartType.LINE;

      title = 'Monthly Income vs Expenses Trend';
      break;

    // EXPENSES PIE CHART: Divides your total expenses into slices by category
    case 'Expenses Pie Chart':
      // pie chart of expense distribution by category
      data = [['Category','Total']];

      const pieMap = {};

      expRows.forEach(r => {
        pieMap[r[2]] = (pieMap[r[2]]||0) + (parseFloat(r[3])||0);
      });

      Object.entries(pieMap).forEach(([c,v]) => data.push([c, v]));

      chartType = Charts.ChartType.PIE;

      title = 'Expenses Distribution Pie Chart';
      break;
    
    // NET PROFIT TREND LINE CHART: Shows a single line of Income minus Expenses for each month to highlight your net gain or loss over time
    case 'Net Profit Trend':
      // finding monthly net proftit by subracting total income by total expenses
      const netArr = Array(12).fill(0).map(()=>({i:0,e:0}));

      incRows.forEach(r => {
        const d = new Date(r[4]);

        if (!isNaN(d)) {
          netArr[d.getMonth()].i += parseFloat(r[3])||0;
        }
      });

      expRows.forEach(r => {
        const d = new Date(r[4]);

        if (!isNaN(d)) {
          netArr[d.getMonth()].e += parseFloat(r[3])||0;
        }
      });

      // finding last month
      let lastN = netArr.reduce((idx, m, i)=>(m.i || m.e) ? i:idx, -1);

      if (lastN < 0) {
        return;
      }

      data = [['Month','Net']];
      for (let i = 0; i <= lastN; i++) {
        data.push([monthLabels[i], netArr[i].i - netArr[i].e]);
      }

      chartType = Charts.ChartType.LINE;

      title = 'Monthly Net Profit Trend';

      break;

    // WEEKLY EXPENSES ANALYSIS BAR CHART: Aggregates expenses by calendar week and displays a bar for each week’s total
    case 'Weekly Expenses Analysis':
      // bar chart of weekly expense totals
      data = [['Week','Expenses']];

      const weekMap = {};

      expRows.forEach(r => {
        const d = new Date(r[4]);

        if (!isNaN(d)) {
          const jan1 = new Date(d.getFullYear(),0,1);

          const diff = Math.floor((d - jan1)/(1000*60*60*24));
          const w = Math.ceil((diff + jan1.getDay()+1)/7);

          const lbl = `${d.getFullYear()}-W${w}`;

          weekMap[lbl] = (weekMap[lbl]||0) + parseFloat(r[3])||0;
        }
      });

      Object.entries(weekMap).sort().forEach(([wk, v]) => data.push([wk, v]));

      chartType = Charts.ChartType.BAR;

      title = 'Weekly Expenses Analysis';

      break;
    
    // SAVINGS VS EXPENSES COLUMN CHART: Compares your target savings amount against the actual expense total for each month
    case 'Savings vs Expenses':
      // comparing fixed savings amount vs actual monthly expenses
      const savings = parseFloat(dash.getRange('B9').getValue()) || 0;
      const monthlyExp = Array(12).fill(0);

      expRows.forEach(r => {
        const d = new Date(r[4]);

        if (!isNaN(d)) {
          monthlyExp[d.getMonth()] += parseFloat(r[3]) || 0;
        }
      });

      let lastMonth = monthlyExp.reduce((idx, val, i) => val ? i : idx, -1);
      if (lastMonth < 0) {
        return;
      }

      data = [['Month', 'Expenses', 'Expected Savings']];
      for (let i = 0; i <= lastMonth; i++) {
        data.push([monthLabels[i], monthlyExp[i], savings]);
      }

      chartType = Charts.ChartType.COLUMN;
      title = 'Monthly Expenses vs Expected Savings';
      break;

    // DEFAULT CASE: nothing is shown
    default:
      return;
  }

  // if only header row, nothing to plot
  if (data.length < 2) {
    return;
  }

  // prevent the first column header from plotting as a value
  data[0][0] = '';

  // write to helper sheet and hide it
  const helperName = 'Dashboard_ChartData';
  let helper = ss.getSheetByName(helperName) || ss.insertSheet(helperName);
  helper.clear().hideSheet();
  helper.getRange(1,1,data.length,data[0].length).setValues(data);

  // build explicit legend labels from header row
  const headers = data[0];
  const seriesOpts = {};
  for (let col = 1; col < headers.length; col++) {
    seriesOpts[col-1] = { labelInLegend: headers[col] };
  }

  // construct and insert the chart on Dashboard
  const chart = dash.newChart()
    .setChartType(chartType)
    .addRange(helper.getRange(1,1,data.length,data[0].length))
    .setOption('title', title)
    .setOption('legend', { position: 'top' })
    .setOption('series', seriesOpts)
    .setPosition(10, 4, 0, 0)
    .setOption('width', 900)
    .setOption('height', 400)
    .build();

  dash.insertChart(chart);
}