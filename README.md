# Budget Tracker – Installation & User Guide

## 📦 Installation Instructions

1. **Open a new Google Sheet.**  
2. **Add / Install the Budget Tracker Add-on**  
   - If installed from the **Google Workspace Marketplace**, `onInstall()` will run automatically.  
3. **If cloned or manually added**, open **Google Apps Script** and run the `onInstall()` function manually to initialize the tracker.

---

## 📊 Sheets Overview

### 1. Dashboard
- Main dashboard for reviewing your **budget summary**
- Displays:
  - **Net Profit**
  - **Total Income**
  - **Total Expenses**
  - **Savings Goal** (based on your chosen Saving %)
  - **Graph** of your choice
- Use the **Category** and **Frequency** dropdowns to filter data.
- Enter your desired **Saving %** to calculate your recommended savings.
- All totals update automatically in real time.

---

### 2. Income Sheet
- Stores all **income transactions**:
  - Description, Frequency, Category, Amount, and Date
- Use the **Enter Transaction UI** to add entries.
- Data should only be edited or deleted using the **Edit/Delete Transactions UI**.

---

### 3. Expenses Sheet
- Stores all **expense transactions**:
  - Description, Frequency, Category, Amount, and Date
- Use the **Enter Transaction UI** to add entries.
- Data should only be edited or deleted using the **Edit/Delete Transactions UI**.

---

### 4. Information Sheet
- Defines **category** and **frequency** options used across the tracker.
- Edit these lists to customize your experience.
- Do **not** modify the header row (Row 1).
- All dropdowns will automatically update when new categories/frequencies are added.

---

### 5. Stocks Sheet
- Tracks stock information:
  - **Ticker Symbol**, **Shares Bought**, **Value per Share (Buy Price)**
- Automatically displays:
  - **Current Stock Value**
  - **Gain/Loss per share** and **total**
- Add/edit stocks only through the **Manage Stocks UI**.

---

## 💡 Directions & Help
1. Click the **Help** button on the toolbar.  
2. Scroll through the sidebar to find assistance for any feature.

---

## 💰 Entering Transactions

### Method 1 – Manual Entry
1. Click **Budget Tracker → Enter Transactions**.  
2. Choose **Type** (*Income* or *Expense*).  
3. Enter:
   - Description  
   - Frequency (customizable under **Information** tab)  
   - Category (customizable under **Information** tab)  
   - Amount  
   - Date  
   - Notes  
4. Press **Submit** to save.  

> ✅ Multiple transactions can be entered without closing the window.

---

### Method 2 – Importing via CSV
1. Click **Budget Tracker → Enter Transactions**.  
2. Select **Choose File / Import CSV**.  
3. Upload your CSV file.  
4. Click **Submit**.  

> ⚠️ CSV must follow the provided format example.

---

## 📝 Editing or Removing Transactions
1. Click **Budget Tracker → Edit/Delete Transactions**.  
2. Select the **Type** (*Income* or *Expense*).  
3. Make edits directly in the table and click **Save**, or remove a transaction with **Delete**.  
4. Close the window — changes apply automatically.

---

## ⚙️ Customizing Categories & Frequencies
1. Open the **Information** sheet.  
2. Edit values in:
   - **Column 1** → Categories  
   - **Column 2** → Frequencies  
3. Dropdown menus will automatically refresh.

---

## 📈 Managing Stocks

### Add a Stock
1. Click **Budget Tracker → Manage Stocks**.  
2. Enter:
   - Stock ticker  
   - Number of shares  
   - Purchase price per share  
3. Click **Add Stock**.

### Edit or Remove a Stock
1. Open **Manage Stocks** again.  
2. Existing stocks will appear in a table (if any).  
3. Edit details and click **Save**, or click **Delete** to remove.

---

## 🧭 UI Overview

| Element | Description |
|----------|-------------|
| **Category Filter** | Filter by income/expense category |
| **Frequency Filter** | Filter by transaction frequency |
| **Net Profit** | Shows net profit of all transactions |
| **Total Income / Expenses** | Displays total values |
| **Savings %** | Input your desired savings percentage |
| **Amount to Save** | Automatically calculated savings goal |
| **Chart Type** | Select graph type for display |

---

## 🧩 Recent Updates (Based on User Study)

- Added **Directions menu** with:
  - “View Instructions”  
  - “Show Savings Help”  
  - “Reset Tracker”
- **View Instructions UI** now appears upon installation.
- **Show Savings Help UI** assists users with the Savings feature.
- **Reset Tracker** button restores the sheet to defaults.
- Added **Import CSV** support for bulk transaction entry.
- Merged **Graphs Sheet** into the **Dashboard** with a chart selector dropdown.
- Enhanced **Information Sheet** synchronization with dropdown updates.
- Added **Stocks Sheet** and **Manage Stocks UI** for portfolio tracking.

---
