<div align="center">

# -- ! Superstore Sales Analysis — Excel Dashboard ! --
### *Interactive Excel Dashboard with Pivot Charts, Slicers and Lookup Formulas on 9,993 Retail Orders*

<br/>

> *"A dashboard is a conversation with your data — every slicer is a new question."*

</div>

---

## 📋 Table of Contents

- [📌 Overview](#-overview)
- [🖼️ Project Preview](#️-project-preview)
- [🎯 Problem Statement](#-problem-statement)
- [✨ Key Features](#-key-features)
- [🏗️ Project Structure](#️-project-structure)
- [🔄 Project Workflow](#-project-workflow)
- [📥 Part A — Dataset](#-part-a--dataset)
- [📊 Part B — Dashboard, Pivot Tables & Formulas](#-part-b--dashboard-pivot-tables--formulas)
- [🛠️ Tech Stack](#️-tech-stack)
- [📈 Results & Insights](#-results--insights)
- [⚠️ Notes & Possible Improvements](#️-notes--possible-improvements)
- [🏆 Advantages](#-advantages)
- [🚀 How to Use](#-how-to-use)
- [📄 License](#-license)
- [👤 Author](#-author)
- [🙏 Acknowledgements](#-acknowledgements)

---

## 📌 Overview

**Superstore Sales Analysis** is a four-sheet Microsoft Excel workbook built on the well-known *Sample – Superstore* retail dataset (**9,993 order lines, 2014 – 2017**). It turns the raw data into an interactive **dashboard** with five KPI cards, six charts and three slicers (**Region**, **Segment** and **Category**), supported by seven pivot tables and a sheet of lookup formulas.

This project is designed to:
- Practise the full Excel analysis cycle, from raw data to a finished dashboard
- Build pivot tables, pivot charts and slicers on the Excel Data Model
- Use structured table references with `SUM`, `AVERAGE`, `COUNT`, `INDEX`, `MATCH`, `MODE` and `VLOOKUP`
- Create calculated columns that classify each order (Customer Value, Profit Analysis)
- Present sales, profit, quantity and discount in one clear, consistent design

---

## 🖼️ Project Preview

<div align="center">

### 📌 Dashboard
![Superstore Sales Analysis Dashboard](Dashboard.png)

### 🗃️ Pivot Tables
![Pivot Tables](Pivot_Tables.png)

### 🔍 Formulas
![Formulas](Formulas.png)

</div>

---

## 🎯 Problem Statement

> **Objective:** Analyse Superstore order data to find out *which regions, segments, categories and states drive sales and profit, how shipping and discounts behave, and where the business loses money.*

| 📂 Sheet | 📄 Purpose | 🔍 Main Tools |
|----------|-----------|---------------|
| **Dashboard** | Interactive one-page sales dashboard | KPI formulas, pivot charts, slicers |
| **SuperStore Dataset** | Source data (Excel Table, 9,993 rows × 20 columns) | Calculated columns with `IF` |
| **Formulas** | Customer lookups | `VLOOKUP`, `INDEX` + `MATCH` |
| **Pivot Tables** | Seven pivot tables that feed the dashboard charts | PivotTables on the Data Model |

---

## ✨ Key Features

| Feature | Description |
|--------|-------------|
| 📌 **KPI Cards** | Total Sales, Total Profit, Total Quantity, Average Discount and Most Purchased Product |
| 🎛️ **Slicers** | Filter the whole dashboard by **Region**, **Segment** and **Category** |
| 📊 **Six Charts** | Pie, column, doughnut, bar and pie charts with data labels |
| 🗃️ **Seven Pivot Tables** | Ship Mode, Segment, Region, Category, Quantity, Discount and States |
| 🔍 **Lookup Formulas** | `VLOOKUP` and `INDEX-MATCH` demos using a customer name as the input |
| 🏷️ **Calculated Columns** | *Customer Value* (High-Class / Low-Class) and *Profit Analysis* (Excellent / Best / Worst) |
| 🎨 **Consistent Design** | Blue theme with a title banner and light-blue chart panels |

---

## 🏗️ Project Structure

```
📦 superstore-excel-dashboard/
│
├── 📄 DhavalKachiya_ExcelDashboard.xlsx   ← Workbook (4 sheets)
│
├── 🖼️ Dashboard.png                       ← Dashboard preview
├── 🖼️ Pivot_Tables.png                    ← Pivot tables preview
├── 🖼️ Formulas.png                        ← Formulas preview
│
└── 📄 README.md                           ← Project documentation
```

**Workbook sheets:**

```
DhavalKachiya_ExcelDashboard.xlsx
 ├── Dashboard             ← 5 KPI cards, 6 charts, 3 slicers
 ├── SuperStore Dataset    ← 9,993 orders × 20 columns (Excel Table)
 ├── Formulas              ← VLOOKUP and INDEX-MATCH demos
 └── Pivot Tables          ← 7 pivot tables
```

---

## 🔄 Project Workflow

```
Raw Superstore Data (9,993 order lines)
            │
            ▼
┌──────────────────────────────────┐
│  Load & Clean Data               │  ← Excel Table + Data Model
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Add Calculated Columns          │  ← Customer Value, Profit Analysis
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Build Pivot Tables              │  ← Ship Mode, Segment, Region, States ...
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Create Pivot Charts & Slicers   │  ← Region, Segment, Category
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Add Lookup Formulas             │  ← VLOOKUP, INDEX-MATCH
└────────────────┬─────────────────┘
                 ▼
┌──────────────────────────────────┐
│  Assemble & Format Dashboard     │  ← KPI cards + layout + theme
└──────────────────────────────────┘
```

---

## 📥 Part A — Dataset

### 📝 1. About the Data

| Property | Value |
|----------|-------|
| 🧾 **Order Lines** | 9,993 (5,009 unique orders) |
| 📅 **Order Period** | 2014 – 2017 |
| 👥 **Customers** | 793 |
| 🗺️ **States / Cities** | 49 states, 531 cities |
| 🌍 **Regions** | Central, East, South, West |
| 🗂️ **Categories** | Furniture, Office Supplies, Technology |
| 📦 **Sub-Categories / Products** | 17 sub-categories, 1,862 product IDs |
| 🚚 **Ship Modes** | First Class, Same Day, Second Class, Standard Class |
| 🏷️ **Segments** | Consumer, Corporate, Home Office |
| ✅ **Missing Values** | None |

### 🗂️ 2. Column Reference

| Column | Type | Description |
|--------|------|-------------|
| `Order ID` | Text | Order number |
| `Order Date`, `Ship Date` | Text (mm-dd-yyyy) | Order and shipping dates |
| `Ship Mode` | Text | Shipping class |
| `Customer ID`, `Customer Name` | Text | Customer code and name |
| `Segment` | Text | Consumer, Corporate or Home Office |
| `City`, `State`, `Region` | Text | Location |
| `Product ID`, `Product Name` | Text | Product code and name |
| `Category`, `Sub-Category` | Text | Product hierarchy |
| `Sales` | Number (₹) | Sales value |
| `Quantity` | Number | Units sold |
| `Discount` | Percentage | Discount given |
| `Profit` | Number (₹) | Profit on the line |
| `Customer Value` | Formula | `=IF([@Sales]>=1500, "High-Class", "Low-Class")` |
| `Profit Analysis` | Formula | `=IF([@Profit]>=1500, "Excellent", IF([@Profit]>=1000, "Best", "Worst"))` |

### 📊 3. Calculated Column Results

| Column | Result | Count |
|--------|--------|-------|
| Customer Value | High-Class (Sales ≥ ₹1,500) | 238 |
| Customer Value | Low-Class | 9,755 |
| Profit Analysis | Excellent (Profit ≥ ₹1,500) | 20 |
| Profit Analysis | Best (₹1,000 – ₹1,499) | 22 |
| Profit Analysis | Worst (below ₹1,000) | 9,951 |

---

## 📊 Part B — Dashboard, Pivot Tables & Formulas

### 📌 4. Dashboard

![Superstore Sales Analysis Dashboard](Dashboard.png)

**KPI cards (formulas use the table `Sample___Superstore`):**

| KPI | Value | Formula |
|-----|-------|---------|
| 💵 **Total Sales** | ₹ 22,96,919.49 | `=SUM(Sample___Superstore[Sales])` |
| 💹 **Total Profit** | ₹ 2,86,409.08 | `=SUM(Sample___Superstore[Profit])` |
| 📦 **Total Quantity** | 9,993 | `=COUNT(Sample___Superstore[Quantity])` |
| 🏷️ **Average Discount** | 15.62% | `=AVERAGE(Sample___Superstore[Discount])` |
| 🏆 **Most Purchased Product** | Binders | `=INDEX(Sub-Category, MODE(MATCH(Sub-Category, Sub-Category, 0)))` |

**Charts:**

| Chart | Type | Shows |
|-------|------|-------|
| Total Sales by Ship Mode | 🥧 Pie | Standard Class 59%, Second Class 20%, First Class 15%, Same Day 6% |
| Sales & Profits by Customer Segments | 📊 Clustered column | Consumer leads in both sales and profit |
| Total Sales by Region | 🍩 Doughnut | West 32%, East 29%, Central 22%, South 17% |
| Sales & Profits by States | 📊 Clustered column | Top 5 states by sales; Texas and Pennsylvania show negative profit |
| Average Discount by Customer Segments | 🥧 Pie | Consumer 15.81%, Corporate 15.82%, Home Office 14.70% |
| Quantities by Category | 📊 Bar | Office Supplies 22,906, Furniture 8,026, Technology 6,939 |

**Slicers:** `Region`, `Segment` and `Category` filter all charts together.

---

### 🗃️ 5. Pivot Tables

![Pivot Tables](Pivot_Tables.png)

| Pivot Table | Rows | Values | Feeds Chart |
|-------------|------|--------|-------------|
| Ship Mode | Ship Mode | Total Sales | Sales by Ship Mode |
| Customer Segment | Segment | Total Sales, Total Profits | Sales & Profits by Segments |
| Region | Region | Total Sales | Sales by Region |
| Category (quantity) | Category | Quantities | Quantities by Category |
| Customer Segments (discount) | Segment | Average Discount | Average Discount by Segments |
| Category (sales) | Category | Total Sales | Category summary |
| States | State (top 5 by sales) | Total Sales, Total Profits | Sales & Profits by States |

**Key numbers from the pivot tables:**

| Ship Mode | Sales (₹) | | Segment | Sales (₹) | Profit (₹) |
|-----------|-----------|-|---------|-----------|------------|
| Standard Class | 13,57,934.37 | | Consumer | 11,61,401.35 | 1,34,119.21 |
| Second Class | 4,59,193.57 | | Corporate | 7,06,146.37 | 91,979.13 |
| First Class | 3,51,428.42 | | Home Office | 4,29,371.78 | 60,310.74 |
| Same Day | 1,28,363.13 | | **Total** | **22,96,919.49** | **2,86,409.08** |

| Region | Sales (₹) | | Category | Sales (₹) | Quantity |
|--------|-----------|-|----------|-----------|----------|
| West | 7,25,457.82 | | Technology | 8,36,154.03 | 6,939 |
| East | 6,78,499.87 | | Furniture | 7,41,718.42 | 8,026 |
| Central | 5,01,239.89 | | Office Supplies | 7,19,047.03 | 22,906 |
| South | 3,91,721.91 | | **Total** | **22,96,919.49** | **37,871** |

| State (Top 5 by Sales) | Sales (₹) | Profit (₹) |
|------------------------|-----------|------------|
| California | 4,57,687.63 | 76,381.39 |
| New York | 3,10,876.27 | 74,038.55 |
| Texas | 1,70,188.05 | **-25,729.36** |
| Washington | 1,38,641.27 | 33,402.65 |
| Pennsylvania | 1,16,511.91 | **-15,559.96** |
| **Total** | **11,93,905.13** | **1,42,533.27** |

---

### 🔍 6. Formulas Sheet

![Formulas](Formulas.png)

| Function | Input | Output | Formula |
|----------|-------|--------|---------|
| `VLOOKUP` | Customer Name: **Harold Pawlan** | State: **Texas** | `=VLOOKUP(C3, Sample___Superstore[[#All],[Customer Name]:[Customer Value]], 4, FALSE)` |
| `INDEX` + `MATCH` | Customer Name: **Brosina Hoffman** | City: **Los Angeles** | `=INDEX(Sample___Superstore[[#All],[City]], MATCH(C7, Sample___Superstore[[#All],[Customer Name]], 0))` |

> 💡 `INDEX-MATCH` can look in any direction, while `VLOOKUP` can only return columns to the **right** of the lookup column.

---

## 🛠️ Tech Stack

| Tool | Purpose |
|------|---------|
| 📗 **Microsoft Excel 2016+ (desktop)** | Workbook, formulas and dashboard |
| 🗃️ **Excel Data Model** | Source for pivot tables and slicers |
| 📊 **PivotTables & PivotCharts** | Aggregations and charts |
| 🎛️ **Slicers** | Interactive filtering by Region, Segment and Category |
| 🧮 **`SUM`, `AVERAGE`, `COUNT`, `IF`** | KPI and calculated-column formulas |
| 🔍 **`VLOOKUP`, `INDEX`, `MATCH`, `MODE`** | Lookups and most-purchased product |
| 🧱 **Structured table references** | Formulas such as `Sample___Superstore[Sales]` |

---

## 📈 Results & Insights

- 💵 **Overall** — ₹22,96,919 in sales and ₹2,86,409 in profit, a **12.5% profit margin**, with an average discount of **15.62%**.
- 🌍 **Regions** — **West** leads with 32% of sales (₹7,25,458), followed by East (29%). **South** is smallest at 17% (₹3,91,722).
- 🗂️ **Categories** — Technology has the highest sales (₹8,36,154) and profit (₹1,45,455). Office Supplies sells by far the most units (22,906), and Furniture earns only ₹18,463 profit on ₹7,41,718 in sales (about **2.5% margin**).
- 🚚 **Shipping** — **Standard Class** carries 59% of sales; Same Day is only 6%.
- 👥 **Segments** — **Consumer** brings in about half of all sales (₹11,61,401) and profit (₹1,34,119). Home Office receives the lowest average discount (14.70%).
- 🗺️ **States** — **California** (₹4,57,688) and **New York** (₹3,10,876) lead on both sales and profit, but **Texas** (-₹25,729) and **Pennsylvania** (-₹15,560) sell well and still lose money.
- 📦 **Products** — *Binders* is the most frequently purchased sub-category (1,523 order lines). Phones (₹3,30,007) and Chairs (₹3,28,168) bring in the most sales, while Tables, Bookcases and Supplies have negative total profit.
- ⚠️ **Loss-making orders** — 1,870 order lines (18.7%) have a negative profit, which points to discounting as an area to review.

---

## ⚠️ Notes & Possible Improvements

These are observations from reading the workbook, offered as ideas for a future version:

| Area | Observation | Suggestion |
|------|-------------|------------|
| 📦 **Total Quantity KPI** | The card uses `COUNT(Quantity)`, which counts **order lines** (9,993), not units. Total units sold are **37,871**, the figure shown in the pivot table. | Use `=SUM(Sample___Superstore[Quantity])`. |
| 🏷️ **Profit Analysis column** | Any line with profit below ₹1,000 is labelled "Worst", so 9,951 of 9,993 lines get that label, including profitable ones. | Use clearer bands, e.g. Loss / Low / Medium / High profit. |
| 🔍 **Lookup results** | Some customers appear in several cities and states (Harold Pawlan has orders in 7 states), and both lookups return only the **first** match. | Use `XLOOKUP`, `FILTER` or a Customer ID, which is unique per customer. |
| 📅 **Dates** | `Order Date` and `Ship Date` are stored as text, not true dates. | Convert them to date values so trends over time can be analysed. |
| 🥧 **Average Discount chart** | A pie chart suits parts of a whole, but averages do not add up to 100%. The three slices are almost identical. | Use a column chart with data labels. |
| ✏️ **Chart title** | "Averge Discount by Customer Segments" has a typo. | Change to "Average". |

---

## 🏆 Advantages

| Advantage | Detail |
|-----------|--------|
| 🎓 **Beginner Friendly** | Simple layout that covers pivot tables, slicers and lookups |
| 🎛️ **Interactive** | Slicers update every chart at once |
| 📚 **Educational** | Each sheet teaches a distinct Excel technique |
| 🔄 **Reusable Structure** | Source data sits in an Excel Table, so formulas and pivots expand with new rows |
| 🧪 **Extensible** | Easy to add trend charts, profit margin measures or a customer ranking |

---

## 🚀 How to Use

1. **Open** `DhavalKachiya_ExcelDashboard.xlsx` in Microsoft Excel (desktop).
2. **Go to the Dashboard** and click the **Region**, **Segment** or **Category** slicers to filter the charts.
3. **Open Pivot Tables** to see the summaries behind each chart.
4. **Open Formulas** and change the customer name in the input cells to test `VLOOKUP` and `INDEX-MATCH`.
5. **Refresh** the data after changes: **Data → Refresh All**.

---

## 📄 License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for full details.

```
MIT License — Free to use, modify, and distribute with attribution.
```

---

## 👤 Author

<div align="center">

### Dhaval Kachiya

[![GitHub](https://img.shields.io/badge/GitHub-yourhandle-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-Connect-0077B5?style=for-the-badge&logo=linkedin&logoColor=white)](https://www.linkedin.com/in/)

> *"Every dataset has a story — build the dashboard that tells it."*

**📍 Location:** India \
**🛠️ Skills:** Microsoft Excel · Pivot Tables · Dashboards · Data Analysis · Data Visualisation

</div>

---

## 🙏 Acknowledgements

- 📗 [Microsoft Excel Support](https://support.microsoft.com/excel) — Official function and feature reference
- 🛒 *Sample – Superstore* dataset — Widely used retail dataset for BI practice
- 📖 [Exceljet](https://exceljet.net/) — Clear formula examples
- 💬 [Stack Overflow Community](https://stackoverflow.com/) — Problem-solving support

---

<div align="center">

---

*Made with ❤️ and ☕ — Last updated: 26 December, 2026*

</div>
