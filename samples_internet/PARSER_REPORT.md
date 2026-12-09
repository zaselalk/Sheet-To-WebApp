# Parser results on real-world Excel files

Parser: `backend/app/excel_engine.py` · 14 files · each run isolated with 120s timeout

| File | Time | Result | Sheets | Data rows | Formula cols | Dropdowns | Suggested links | Macros |
|---|---:|---|---:|---:|---:|---:|---:|---|
| `01_sample-sales-data.xlsx` | 0.4s | OK | 1 | 390 | 0 | 0 | 0 | no |
| `02_sales-data-laura.xlsx` | 71.7s | OK | 1 | 9999 | 0 | 0 | 0 | no |
| `03_codense-employee.xlsx` | 0.7s | OK | 1 | 1000 | 0 | 0 | 0 | no |
| `04_codense-sales-2.xlsx` | 0.5s | OK | 1 | 1000 | 0 | 0 | 0 | no |
| `05_inventory-data.xlsx` | 2.3s | OK | 2 | 34222 | 0 | 0 | 1 | no |
| `06_supplier-quality.xlsx` | 0.7s | OK | 5 | 54 | 0 | 0 | 0 | no |
| `07_purchase-orders.xlsx` | 1.6s | OK | 6 | 490 | 13 | 0 | 0 | no |
| `08_sales-transactions.xlsx` | 0.7s | OK | 2 | 476 | 3 | 0 | 0 | no |
| `09_bicycle-inventory.xlsx` | 0.5s | OK | 1 | 24 | 3 | 0 | 0 | no |
| `10_project-tracker-template.xlsx` | 0.6s | OK | 5 | 70 | 26 | 5 | 1 | no |
| `11_sales-data-dashboard.xlsx` | 17.2s | OK | 8 | 12539 | 4 | 0 | 0 | no |
| `12_aadizone-assignment-16-17.xlsx` | 0.6s | OK | 7 | 45 | 9 | 0 | 0 | no |
| `13_adventureworks-sales.xlsx` | 41.5s | OK | 7 | 263562 | 0 | 0 | 0 | no |
| `14_store-regional-sales-db.xlsx` | 0.4s | OK | 2 | 104 | 1 | 0 | 0 | no |

## Per-sheet detail

### `01_sample-sales-data.xlsx`

- **Sheet1** — header row 1, 390 rows, 5 cols, 0 chart(s), include=True
  - types: {'integer': 3, 'text': 1, 'number': 1}
  - first row: `{'Postcode': '2121', 'Sales_Rep_ID': 456, 'Sales_Rep_Name': 'Jane', 'Year': 2011, 'Value': 84219.49731068664}`

### `02_sales-data-laura.xlsx`

- **Sheet1** — header row 1, 9999 rows, 5 cols, 0 chart(s), include=True
  - types: {'date': 1, 'text': 2, 'integer': 1, 'number': 1}
  - first row: `{'Date': '2020-12-17', 'Product': 'Widget', 'Colour': 'Blue', 'Qty': 15, 'Price': 5.7}`

### `03_codense-employee.xlsx`

- **Data** — header row 1, 1000 rows, 14 cols, 0 chart(s), include=True
  - types: {'text': 9, 'integer': 2, 'date': 2, 'number': 1}
  - first row: `{'EEID': 'E02387', 'Full Name': 'Emily Davis', 'Job Title': 'Sr. Manger', 'Department': 'IT', 'Business Unit': 'Research & Development', 'Gender': 'Female', 'Ethnicity': 'Black', 'Age': 55, 'Hire Date': '2016-04-08', 'An`

### `04_codense-sales-2.xlsx`

- **sales data** — header row 1, 1000 rows, 17 cols, 0 chart(s), include=True
  - types: {'text': 6, 'date': 2, 'integer': 4, 'number': 5}
  - first row: `{'Region': 'Middle East and North Africa', 'Country': 'Libya', 'Item Type': 'Cosmetics', 'Rep Name': 'Lauren Marshall', 'Sales Channel': 'Offline', 'Order Priority': 'M', 'Order Date': '2014-10-18', 'Order ID': 686800706`

### `05_inventory-data.xlsx`

- **Past Orders** — header row 1, 33919 rows, 3 cols, 0 chart(s), include=True
  - types: {'date': 1, 'text': 1, 'number': 1}
  - first row: `{'Order Date': '2019-11-19', 'SKU ID': '3084CA', 'Order Quantity': 1}`
- **Stock** — header row 1, 303 rows, 6 cols, 0 chart(s), include=True
  - types: {'text': 2, 'number': 2, 'integer': 2}
  - first row: `{'SKU ID': '1009AA', 'Current Stock Quantity': 7210, 'Units (Nos/Kg)': 'Kg', 'Average Lead Time (days)': 30, 'Maximum Lead Time (days)': 48, 'Unit Price': 28.76326}`
- links: [('past_orders.SKU ID', 'stock.SKU ID')]

### `06_supplier-quality.xlsx`

- **Info** — header row 1, 5 rows, 1 cols, 0 chart(s), include=False
  - types: {'text': 1}
  - first row: `{'Column B': 'This workbook and related data is provided by Obvience.'}`
- **Supplier Quality ** — header row 1, 2 rows, 1 cols, 0 chart(s), include=False
  - types: {'text': 1}
  - first row: `{'Column Z': 'Power View can only print one sheet at a time.'}`
- **Top Bottom Analysis** — header row 1, 2 rows, 1 cols, 0 chart(s), include=False
  - types: {'text': 1}
  - first row: `{'Column Z': 'Power View can only print one sheet at a time.'}`
- **Downtime Analysis** — header row 1, 2 rows, 1 cols, 0 chart(s), include=False
  - types: {'text': 1}
  - first row: `{'Column Z': 'Power View can only print one sheet at a time.'}`
- **Sheet2** — header row 3, 43 rows, 4 cols, 0 chart(s), include=True
  - types: {'text': 1, 'integer': 3}
  - first row: `{'Row Labels': '2013', 'Total Defect Qty': 23027902, 'Total Defect Qty Goal': None, 'Total Defect Qty Status': -1}`

### `07_purchase-orders.xlsx`

- **Data** — header row 3, 94 rows, 20 cols, 6 chart(s), include=True
  - types: {'text': 10, 'integer': 5, 'number': 3, 'date': 2}
  - formulas: ['=E4*F4', '=MAX(F4:F97)', '=COUNTIF($D$4:$D$97,P14)', '=Q14/94']
  - first row: `{'Supplier': 'Hulkey Fasteners', 'Order No.': 'Aug11001', 'Item No.': 1122, 'Item Description': 'Airframe fasteners', 'Item Cost': 4.25, 'Quantity': 19500, 'Cost per order': 82875.0, 'A/P Terms (Months)': 30, 'Order Date`
- **Mean** — header row 1, 97 rows, 2 cols, 0 chart(s), include=True
  - types: {'text': 1, 'number': 1}
  - formulas: ['= COUNT(B2:B95)']
  - first row: `{'Observation': 'x1', 'Cost per order': 2700}`
- **Median** — header row 1, 94 rows, 4 cols, 0 chart(s), include=True
  - types: {'integer': 1, 'number': 2, 'text': 1}
  - formulas: ['=B48']
  - first row: `{'Rank': 1, 'Cost per order': 68.75, 'Column C': None, 'Column D': None}`
- **Variance** — header row 1, 97 rows, 4 cols, 0 chart(s), include=True
  - types: {'text': 2, 'number': 2}
  - formulas: ['= COUNT(B2:B95)', '=B2-$B$99', '=C2^2']
  - first row: `{'Observation': 'x1', 'Cost per order': 2700, '(xi - mean)': 2700, '(xi - mean)^2': 7290000}`
- **z-scores** — header row 1, 96 rows, 4 cols, 0 chart(s), include=True
  - types: {'text': 3, 'number': 1}
  - formulas: ['=AVERAGE(B2:B95)', '=(B2-$B$97)/$B$98', '=AVERAGE(B2:B95)']
  - first row: `{'Observation': 'x74', 'Cost per order': 68.75, 'z-score': None, 'Column E': None}`
- **Descriptive Statistics** — header row 1, 12 rows, 4 cols, 0 chart(s), include=True
  - types: {'text': 2, 'number': 2}
  - first row: `{'Cost per order': 'Mean', 'Column B': 26295.31914893617, 'A/P Terms (Months)': 'Mean', 'Column D': 30.638297872340427}`

### `08_sales-transactions.xlsx`

- **Sheet1** — header row 4, 4 rows, 4 cols, 0 chart(s), include=True
  - types: {'text': 1, 'integer': 3}
  - first row: `{'Row Labels': 'East', 'Book': 56, 'DVD': 42, 'Grand Total': 98}`
- **Data** — header row 3, 472 rows, 16 cols, 0 chart(s), include=True
  - types: {'integer': 5, 'text': 10, 'number': 1}
  - formulas: ['=VLOOKUP(M10,A3:H475,3,0)', '=VLOOKUP(M10,A3:H475,5,0)', '=VLOOKUP(M10,A3:H475,4,0)']
  - first row: `{'Cust ID': 10001, 'Region': 'East', 'Payment': 'Paypal', 'Transaction Code': 93816545, 'Source': 'Web', 'Amount': 20.19, 'Product': 'DVD', 'Time Of Day': '22:19:00', 'Column L': None, 'Column M': None, 'Column N': None,`

### `09_bicycle-inventory.xlsx`

- **Data** — header row 3, 24 rows, 11 cols, 0 chart(s), include=True
  - types: {'integer': 3, 'text': 5, 'number': 3}
  - formulas: ['=G4*D4', '=(H4/$H$28)', '=I4+I5']
  - first row: `{'ID': 20, 'Product Category': 'Road', 'Product Name': 'Runroad 5000', 'Purchase Cost': 450.95, 'Selling Price': 599.99, 'Supplier': 'Run-Up Bikes', 'Quantity on Hand': 5, 'Inventory Value': 2254.75, 'Percentage of Inven`

### `10_project-tracker-template.xlsx`

- **Instructions** — header row 10, 19 rows, 3 cols, 0 chart(s), include=True
  - types: {'text': 3}
  - first row: `{'Projects': 'Tasks', 'Column B': None, 'One row per project: ID, name, owner, start and due dates, and a status you pick (Active, On Hold, Complete). It also holds the As Of Date input in B2. Calculated columns show tas`
- **Projects** — header row 4, 6 rows, 14 cols, 0 chart(s), include=True
  - types: {'text': 5, 'enum': 2, 'date': 2, 'number': 5}
  - formulas: ["=SUMIF('Tasks'!$B$5:$B$30,$A5,'Tasks'!$S$5:$S$30)", "=SUMIF('Tasks'!$B$5:$B$30,$A5,'Tasks'!$G$5:$G$30)", "=SUMIF('Tasks'!$B$5:$B$30,$A5,'Tasks'!$J$5:$J$30)", '=IFERROR(I5/H5,0)']
  - dropdowns: {'Owner': ['Maria Lopez', 'Devon Clark', 'Priya Shah', 'Sam Okafor', 'Jordan Reyes'], 'Status': ['Active', 'On Hold', 'Complete']}
  - first row: `{'Project ID': 'P-101', 'Project Name': 'Website Refresh', 'Owner': 'Maria Lopez', 'Start Date': '2026-08-10', 'Due Date': '2026-11-20', 'Status': 'Active', 'Tasks': 6.0, 'Planned Hours': 86.0, 'Done Hours': 48.0, '% Com`
- **Tasks** — header row 4, 26 rows, 19 cols, 0 chart(s), include=True
  - types: {'text': 8, 'enum': 3, 'integer': 7, 'date': 1}
  - formulas: ['=IFERROR(INDEX(\'Projects\'!$B$5:$B$10,MATCH($B5,\'Projects\'!$A$5:$A$10,0)),"(unknown project)")', '=IF(H5="Yes",G5,0)', '=IF(H5="Yes",0,MAX(0,\'Projects\'!$B$2-I5))', '=IF(H5="Yes","Done",IF(K5>0,"Overdue",IF(I5-\'Projects\'!$B$2<=7,"Due Soon","Open")))']
  - dropdowns: {'Project ID': ['P-101', 'P-102', 'P-103', 'P-104', 'P-105', 'P-106'], 'Owner': ['Maria Lopez', 'Devon Clark', 'Priya Shah', 'Sam Okafor', 'Jordan Reyes'], 'Done? (Yes/No)': ['Yes', 'No']}
  - first row: `{'Task ID': 'T-101', 'Project ID': 'P-101', 'Project Name': 'Website Refresh', 'Task': 'Content inventory', 'Owner': 'Maria Lopez', 'Depends On': None, 'Planned Hours': 8, 'Done? (Yes/No)': 'Yes', 'Due Date': '2026-08-21`
- **Team** — header row 4, 5 rows, 9 cols, 0 chart(s), include=True
  - types: {'text': 3, 'integer': 3, 'number': 3}
  - formulas: ['=COUNTIFS(\'Tasks\'!$E$5:$E$30,$A5,\'Tasks\'!$H$5:$H$30,"No")', '=SUMIFS(\'Tasks\'!$G$5:$G$30,\'Tasks\'!$E$5:$E$30,$A5,\'Tasks\'!$H$5:$H$30,"No")', "=SUMIF('Tasks'!$E$5:$E$30,$A5,'Tasks'!$M$5:$M$30)", '=SUMIFS(\'Tasks\'!$G$5:$G$30,\'Tasks\'!$E$5:$E$30,$A5,\'Tasks\'!$H$5:$H$30,"No",\'Tasks\'!$I$5:$I$30,"<="&(\'Projects\'!$B$2+14))']
  - first row: `{'Name': 'Maria Lopez', 'Role': 'Content lead', 'Weekly Capacity (hrs)': 20, 'Open Tasks': 2, 'Open Hours': 30.0, 'Overdue Tasks': 0.0, 'Hours Due in 14 Days': 0, 'Load % of 2 Weeks': 0.0, 'Load': 'OK'}`
- **Dashboard** — header row 6, 14 rows, 6 cols, 0 chart(s), include=True
  - types: {'text': 6}
  - formulas: ['=COUNTIF(\'Projects\'!$F$5:$F$10,"Active")']
  - first row: `{'Metric': 'Active projects', 'Result': 4, 'How it is calculated': 'Projects on the Projects sheet with Status set to Active.', 'Column D': None, 'Column E': None, 'Column F': None}`
- links: [('tasks.Project ID', 'projects.Project ID')]

### `11_sales-data-dashboard.xlsx`

- **Data** — header row 1, 9993 rows, 11 cols, 0 chart(s), include=True
  - types: {'date': 1, 'integer': 2, 'text': 6, 'number': 2}
  - formulas: ['=YEAR(A2)', '=TEXT(A2,"mmm")']
  - first row: `{'Order Date': '2014-01-13', 'Year': 2014, 'Month': 'Jan', 'Customer Name': 'Chris Selesnick', 'State': 'Louisiana', 'Category': 'Office Supplies', 'Sub-Category': 'Envelopes', 'Product Name': 'Brown Kraft Recycled Envel`
- **Sales by Sub-Category** — header row 1, 17 rows, 4 cols, 1 chart(s), include=True
  - types: {'text': 2, 'number': 2}
  - formulas: ['=A2', '=B2']
  - first row: `{'Sub-Category': 'Phones', 'Sum of Sales': 330007.099999999, 'Column D': 'Phones', 'Column E': 330007.099999999}`
- **Profit Gained over Time** — header row 2, 4 rows, 4 cols, 1 chart(s), include=True
  - types: {'integer': 1, 'number': 3}
  - first row: `{'Year': 2014, 'Furniture': 5469.77, 'Office Supplies': 22593.4, 'Technology': 21492.95}`
- **Monthly Sales** — header row 1, 12 rows, 2 cols, 1 chart(s), include=True
  - types: {'text': 1, 'number': 1}
  - first row: `{'Month': 'Jan', 'Sum of Sales': 94924.87}`
- **Top Profit Makers (Customers)** — header row 1, 5 rows, 2 cols, 1 chart(s), include=True
  - types: {'text': 1, 'number': 1}
  - first row: `{'Customer Name': 'Tamara Chand', 'Sum of Profit': 8981.32}`
- **Top Sales Makers (States)** — header row 1, 10 rows, 2 cols, 1 chart(s), include=True
  - types: {'text': 1, 'number': 1}
  - first row: `{'State': 'California', 'Sum of Sales': 457687.680000001}`
- **Customer Count** — header row 2, 2498 rows, 4 cols, 1 chart(s), include=True
  - types: {'integer': 3, 'text': 1}
  - first row: `{'2014': 2014, 'Chris Selesnick': 'Natalie DeCherney', 'Year': 2014, 'Count of Customer Name': 595}`
- **Dashboard** — header row 1, 0 rows, 1 cols, 5 chart(s), include=False
  - types: {'text': 1}

### `12_aadizone-assignment-16-17.xlsx`

- **PLACE VS PROFIT** — header row 4, 4 rows, 6 cols, 1 chart(s), include=True
  - types: {'text': 1, 'integer': 5}
  - first row: `{'Row Labels': 'Jan', 'ANDRAPRADESH': 2250000, 'KERALA': 1500000, 'PUNJAB': 2187000, 'WEST BENGAL': 1800000, 'Grand Total': 7737000}`
- **MONTH VS PROFIT 16** — header row 3, 8 rows, 2 cols, 1 chart(s), include=True
  - types: {'text': 1, 'integer': 1}
  - first row: `{'Row Labels': 'CPU CABINET', 'Sum of PROFTIS': 23228000}`
- **MONTH VS UNIT 16** — header row 3, 4 rows, 2 cols, 1 chart(s), include=True
  - types: {'text': 1, 'integer': 1}
  - first row: `{'Row Labels': 'JANUARY', 'Sum of UNIT SOLD': 5807}`
- **Sheet8** — header row 4, 4 rows, 6 cols, 1 chart(s), include=True
  - types: {'text': 1, 'integer': 5}
  - first row: `{'Row Labels': 'BIHAR', 'JANUARY': 13090000, 'FEBRUARY': 12384000, 'MARCH': 5605000, 'APRIL': 10000000, 'Grand Total': 41079000}`
- **DASHBOARD** — header row 1, 0 rows, 1 cols, 3 chart(s), include=False
  - types: {'text': 1}
- **Q.16** — header row 1, 16 rows, 11 cols, 0 chart(s), include=True
  - types: {'text': 4, 'integer': 6, 'date': 1}
  - formulas: ['=E2*F2', '=E2*H2', '=I2-G2']
  - first row: `{'COUNTRY': 'INDIA', 'PLACE': 'WEST BENGAL', 'MONTHS': 'JANUARY', 'PRODUCT NAME': 'CPU CABINET', 'UNIT SOLD': 1207, 'PURCHASING  PRICE': 4500, 'TOTAL PURCHASE AMOUNT': 5431500, 'SALES AMOUNT': 8500, 'TOTAL SALES': 102595`
- **Q.17** — header row 2, 9 rows, 8 cols, 1 chart(s), include=True
  - types: {'text': 8}
  - formulas: ['=STANDARDIZE(B3,AVERAGE($B$3:$G$3), _xlfn.STDEV.S($B$3:$G$3))', '=STANDARDIZE(C3,AVERAGE($B$3:$G$3), _xlfn.STDEV.S($B$3:$G$3))', '=STANDARDIZE(D3,AVERAGE($B$3:$G$3), _xlfn.STDEV.S($B$3:$G$3))', '=STANDARDIZE(E3,AVERAGE($B$3:$G$3), _xlfn.STDEV.S($B$3:$G$3))']
  - first row: `{'CAR CLASS': 'TOP SPEED', 'S': 400, 'A': 300, 'S (2)': 400, 'B': 250, 'D': 200, 'C': 160, 'SPARKLINES': None}`

### `13_adventureworks-sales.xlsx`

- **Sales Order_data** — header row 1, 121253 rows, 4 cols, 0 chart(s), include=True
  - types: {'text': 3, 'integer': 1}
  - first row: `{'Channel': 'Reseller', 'SalesOrderLineKey': 43659001, 'Sales Order': 'SO43659', 'Sales Order Line': 'SO43659 - 1'}`
- **Sales Territory_data** — header row 1, 11 rows, 4 cols, 0 chart(s), include=True
  - types: {'integer': 1, 'text': 3}
  - first row: `{'SalesTerritoryKey': 1, 'Region': 'Northwest', 'Country': 'United States', 'Group': 'North America'}`
- **Sales_data** — header row 1, 121253 rows, 15 cols, 0 chart(s), include=True
  - types: {'integer': 10, 'number': 5}
  - first row: `{'SalesOrderLineKey': 43659001, 'ResellerKey': 676, 'CustomerKey': -1, 'ProductKey': 349, 'OrderDateKey': 20170702, 'DueDateKey': 20170712, 'ShipDateKey': 20170709, 'SalesTerritoryKey': 5, 'Order Quantity': 1, 'Unit Pric`
- **Reseller_data** — header row 1, 702 rows, 8 cols, 0 chart(s), include=True
  - types: {'integer': 1, 'text': 7}
  - first row: `{'ResellerKey': -1, 'Reseller ID': '[Not Applicable]', 'Business Type': '[Not Applicable]', 'Reseller': '[Not Applicable]', 'City': '[Not Applicable]', 'State-Province': '[Not Applicable]', 'Country-Region': '[Not Applic`
- **Date_data** — header row 1, 1461 rows, 7 cols, 0 chart(s), include=True
  - types: {'integer': 2, 'date': 1, 'text': 4}
  - first row: `{'DateKey': 20170701, 'Date': '2017-07-01', 'Fiscal Year': 'FY2018', 'Fiscal Quarter': 'FY2018 Q1', 'Month': '2017 Jul', 'Full Date': '2017 Jul, 01', 'MonthKey': 201707}`
- **Product_data** — header row 1, 397 rows, 9 cols, 0 chart(s), include=True
  - types: {'integer': 1, 'text': 6, 'number': 2}
  - first row: `{'ProductKey': 210, 'SKU': 'FR-R92B-58', 'Product': 'HL Road Frame - Black, 58', 'Standard Cost': 868.6342, 'Color': 'Black', 'List Price': 1431.5, 'Model': 'HL Road Frame', 'Subcategory': 'Road Frames', 'Category': 'Com`
- **Customer_data** — header row 1, 18485 rows, 7 cols, 0 chart(s), include=True
  - types: {'integer': 1, 'text': 6}
  - first row: `{'CustomerKey': -1, 'Customer ID': '[Not Applicable]', 'Customer': '[Not Applicable]', 'City': '[Not Applicable]', 'State-Province': '[Not Applicable]', 'Country-Region': '[Not Applicable]', 'Postal Code': '[Not Applicab`

### `14_store-regional-sales-db.xlsx`

- **Pivot** — header row 5, 8 rows, 5 cols, 0 chart(s), include=True
  - types: {'integer': 1, 'number': 4}
  - first row: `{'Row Labels': 1, 'East': None, 'North': None, 'South': 90281.09999999999, 'Grand Total': 90281.09999999999}`
- **Data** — header row 3, 96 rows, 9 cols, 0 chart(s), include=True
  - types: {'integer': 4, 'text': 3, 'number': 2}
  - formulas: ['=F4*G4']
  - first row: `{'ID': 1, 'Store No.': 1, 'Sales Region': 'South', 'Item No.': 2005, 'Item Description': '24" Monitor', 'Unit Price': 229, 'Units Sold': 28, 'Week Ending': 'October', 'Total Sales $': 6412}`
