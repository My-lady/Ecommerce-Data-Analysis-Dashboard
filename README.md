# 🛍️ E-commerce Performance Dashboard (Excel)

An interactive Excel dashboard that turns 2,400 online fashion orders into a one-page view of sales trends, sales channels, popular products, customer satisfaction and delivery speed. Two slicers let anyone filter the whole page by sales channel and by customer gender.

<img width="683" height="368" alt="Ecommerce dashboard" src="https://github.com/user-attachments/assets/750562f5-5520-4f46-aa42-9fbc907b028b" />


---

## 📌 Project at a glance

| | |
|---|---|
| **Tool** | Microsoft Excel (2019 or Microsoft 365, needed for `IFS`) |
| **Data** | 2,400 orders, 20 products, 5 sales channels |
| **Period** | 1 January to 29 March 2025 (13 weeks) |
| **Total sales** | $649.0K from 11,997 items |
| **Market** | California, 58 counties |

---

## 🗂️ Workbook structure

| Sheet | What it holds |
|---|---|
| **Dashboard** | The final one-page dashboard: 5 KPI cards, 6 charts, a heat map and 2 slicers |
| **Pivots** | KPI summary pivot, weekly trend, products by gender, gender split, plus the KPI card formulas |
| **Sheet1** | Sales channel × gender heat map, and state/county totals prepared for a map chart |
| **Sheet2** | Order size distribution and monthly customer ratings |
| **Data** | The raw order data, built into an Excel Table called `orders` |
| **Questions & KPIs** | The planning sheet: the 5 KPIs and 5 business questions the dashboard answers |

---

## 🎯 Step 1: Planning the questions

Before building anything, the **Questions & KPIs** sheet lists what the dashboard must answer. Every chart maps back to one of these.

| KPIs | Business questions |
|---|---|
| Total Orders | What is the trend in the last 13 weeks? |
| Total Quantity | How do our customers like to buy? |
| Total Amount | How many items do they buy per order? |
| Avg. Rating | Which products are popular? |
| Avg. Days to Deliver | What is the overall gender split? |

---

## 🧹 Step 2: Data preparation

The `Data` sheet holds one row per order with these raw columns: **TX ID, Product, Quantity, Unit Price, Amount, Order Date, Ship Date, Customer Gender, Order Mode, Rating C, State, County**.

The range was converted to an **Excel Table** (`orders`, style *Medium 19*). Three calculated columns were added, and because they live inside the Table, each formula fills down automatically.

---

## 🧮 Step 3: Formulas used

### 1. Date subtraction: delivery time
```excel
Days to Deliver:  =orders[[#This Row],[Ship Date]] - orders[[#This Row],[Order Date]]
```
Excel stores dates as numbers, so subtracting them gives the number of days between order and shipping.

### 2. WEEKNUM: weekly trend
```excel
Weeknum:  =WEEKNUM(orders[[#This Row],[Order Date]])
```
Turns each order date into a week number (1 to 13), which feeds the 13-week trend chart.

### 3. IFS: readable gender labels
The raw data uses `M`, `F`, `O` and blanks. `IFS` turns them into full labels and catches the blanks as "Unknown".

```excel
Gender Value:  =IFS(orders[[#This Row],[Customer Gender]]="M", "Male",
                    orders[[#This Row],[Customer Gender]]="F", "Female",
                    orders[[#This Row],[Customer Gender]]="O", "Other",
                    TRUE, "Unknown")
```
`TRUE` as the last test works as an "else", so any blank or unexpected value is still labelled.

### 4. GETPIVOTDATA + TEXT: KPI cards
Each KPI card reads one value from the summary pivot and formats it as text.

```excel
Orders:       =TEXT(GETPIVOTDATA("Count of TX ID", $A$3), "#,##0")
Quantity:     =TEXT(GETPIVOTDATA("Sum of Quantity", $A$3), "#,##0")
Amount:       =TEXT(GETPIVOTDATA("Sum of Amount", $A$3), "$#,##0.0,\K")
Avg Rating:   =TEXT(GETPIVOTDATA("Average of Rating C", $A$3), "0.0")
Avg Days:     =TEXT(GETPIVOTDATA("Average of Days to Deliver", $A$3), "0.0")
```
* `GETPIVOTDATA` keeps pointing at the right value even if the pivot moves or changes size.
* The comma before `\K` divides by 1,000, so 649,019.8 shows as **$649.0K**.

### 5. Linked text boxes
Each KPI card on the Dashboard is a text box linked to a cell (for example `=Pivots!G5`), so the card updates whenever the pivot does.

### 6. Cell references: heat map copy
The channel × gender pivot is copied next to itself with simple references (`=B5`, `=C5`, ...), so conditional formatting can be applied to a plain range instead of the pivot.

---

## 🎨 Step 4: Formatting

| Item | Format | Example |
|---|---|---|
| Order Date, Ship Date | `d-mmm-yy` | 1-Jan-25 |
| Amount (pivots) | US Dollar accounting format | $ 649,019.80 |
| Channel × gender share | Percentage, 1 decimal | 35.3% |
| Heat map | Conditional formatting, colour scale | Darker cell = bigger share |

The Dashboard uses full-size background shapes for a clean, app-style look, with emoji icons on each KPI card.

---

## 📊 Step 5: Pivot tables

All pivot tables use the `orders` Table as their source and share **one pivot cache**, which is what lets one slicer control many charts.

| Pivot table | Sheet | Rows | Columns | Values | Extra setup |
|---|---|---|---|---|---|
| **Summary** | Pivots | none | Values | Count of TX ID, Avg Rating, Sum of Quantity, Avg Days to Deliver, Sum of Amount | Feeds the KPI cards |
| **Trend** | Pivots | Weeknum | Values | Sum of Quantity, Sum of Amount | Feeds the 13-week combo chart |
| **Product** | Pivots | Product | Gender Value | Sum of Quantity | Sorted descending |
| **Gender** | Pivots | Gender Value | none | Sum of Quantity | Sorted descending |
| **Rating** | Sheet1 | Order Mode | Gender Value | Sum of Amount | **Show Values As: % of Grand Total** |
| **Map** | Sheet1 | State → County | Values | Sum of Quantity, Sum of Amount | Grand totals off |
| **Quantity** | Sheet2 | Quantity (grouped) | none | Count of TX ID | Items 9–19 and 20+ grouped manually |
| **Duration** | Sheet2 | Order Date (grouped by month) | Rating C | Count of TX ID | Dates grouped by month |

---

## 📈 Step 6: Charts

| Chart | Type | Question it answers |
|---|---|---|
| **Last 13 weeks trend: Qty & Amount** | Combo line chart, amount on a secondary axis | What is the trend in the last 13 weeks? |
| **How they like to buy** | Heat map (colour-scaled table) | Which channels do each gender use? |
| **Which products are popular, by gender** | Stacked horizontal bar chart | Which products are popular? |
| **How many they buy** | Column chart | How many items are in each order? |
| **Gender split** | Doughnut chart, set inside the column chart | What is the overall gender split? |
| **How long they take to ship** | Column chart | How fast are orders delivered? |
| **How satisfied are our customers** | Clustered column chart (ratings 1–5 per month) | Are ratings changing month to month? |

All charts except the heat map are **pivot charts**, so they update instantly when a slicer changes.

---

## 🎛️ Step 7: Interactivity (slicers)

| Slicer | Connected to |
|---|---|
| **Order Mode** (App, Website, Target.com, Partner App, Instagram) | Summary, Trend, Product, Gender, Quantity, Duration and Rating pivots |
| **Gender Value** (Female, Male, Other, Unknown) | Summary, Trend, Quantity, Duration and Rating pivots |

The Gender slicer is left off the Product and Gender pivots on purpose: those charts already split by gender, so filtering them by gender would empty them out.

Connections were set with **Report Connections**, so one click filters every connected chart and KPI card at once.

---

## 🖥️ The dashboard

Layout:

1. **Title banner:** "PERFORMANCE DASHBOARD"
2. **Left sidebar:** 5 KPI cards (Orders, Quantity, Amount, Avg Rating, Days to deliver) and the 2 slicers
3. **Top row:** 13-week trend, channel × gender heat map, popular products by gender
4. **Bottom row:** order size with the gender doughnut, delivery time, customer satisfaction

**How to use it:** click any slicer button to filter. Hold `Ctrl` to pick more than one option. Use the clear-filter icon at the top of a slicer to reset it.

---

## 💡 Key insights

* **The App is the biggest channel**, bringing in 35% of sales ($229.4K), followed by the Website (24%) and Target.com (18%). Instagram is the smallest at 11%.
* **Sneakers earn the most** ($127.6K) and Jeans come second ($112.9K). T-Shirts sell the most units (1,645) but earn only $49.6K because of their low price.
* **Female customers buy over half of all items** (52%), Male customers 39%.
* **Customers are mostly happy:** 73% of orders are rated 4 or 5, for an average of 4.0, and this stays steady across January, February and March.
* **Most orders ship fast:** 89% are delivered within 4 days, but 23 orders took 13 to 14 days and are worth looking into.
* **Most orders are small:** 55% contain 1 to 3 items, yet 338 orders have 9 or more, so bulk buyers are a real segment.
* **Los Angeles County alone brings in a third of sales** (33%), with San Diego County next at 15%.
* **Week 10 had the highest sales** ($64.9K). Week 1 is the lowest only because it covers just 4 days (1 to 4 January).

---

## 🛠️ Skills demonstrated

KPI planning · Excel Tables and structured references · `WEEKNUM` · `IFS` · Date arithmetic · `GETPIVOTDATA` · `TEXT` with custom formats · Linked text boxes · Pivot tables · Shared pivot cache · Date and number grouping · % of Grand Total · Conditional formatting (colour scale) · Combo chart with secondary axis · Pivot charts · Slicers · Report connections · Dashboard design

---

## 📂 How to open

1. Download `ecommerce-Dashboard.xlsx`.
2. Open it in Excel 2019 or Microsoft 365.
3. Go to the **Dashboard** sheet and start filtering.
