

<div align="center">

<!-- Animated Wave Header -->
<img src="https://capsule-render.vercel.app/api?type=waving&color=0:1B365D,50:2F4F6F,100:217346&height=110&section=header&animation=fadeIn" width="100%" alt="Animated Wave Header" /> <h1 align="center">Superstore Sales Data Dashboard</h1>

<!-- Animated Typing Subtitle -->
<a href="#-project-overview">
  <img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=600&size=20&duration=3000&pause=1000&color=217346&center=true&vCenter=true&width=700&lines=%F0%9F%93%8A+9%2C799+Cleaned+Records+Analyzed+(2015%E2%80%932018);%F0%9F%92%B0+%242%2C261%2C255.18+Total+Superstore+Revenue;%E2%9A%A1+100%25+Formula-Driven+Interactive+Excel+Dashboard;%F0%9F%94%8D+VLOOKUP+%7C+INDEX-MATCH+%7C+SUMIFS+%7C+COUNTIFS+%7C+Nested+IF" alt="Typing Animation" />
</a>

<br/>

<!-- Badges -->
<p>
  <img src="https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white" alt="Microsoft Excel" />
  <img src="https://img.shields.io/badge/Dataset-Superstore_Sales_(train.csv)-2F4F6F?style=for-the-badge" alt="Dataset" />
  <img src="https://img.shields.io/badge/Records-9%2C799_Clean_Rows-0078D4?style=for-the-badge" alt="Records" />
  <img src="https://img.shields.io/badge/Period-2015_–_2018-orange?style=for-the-badge" alt="Period" />
  <img src="https://img.shields.io/badge/Status-Completed-brightgreen?style=for-the-badge" alt="Status" />
</p>

<!-- Quick Navigation -->
<p>
  <a href="#-project-overview">Overview</a> •
  <a href="#-key-performance-indicators-kpis">KPIs</a> •
  <a href="#-workbook-structure">Workbook Guide</a> •
  <a href="#-data-cleaning-log">Data Cleaning</a> •
  <a href="#-key-insights--analytics">Insights</a> •
  <a href="#-how-to-use-the-dashboard">How to Use</a> •
  <a href="#-author">Author</a>
</p>

</div>

---

## 📌 Project Overview

**Superstore Sales Data Dashboard** is an end-to-end, interactive **Microsoft Excel** data analysis and business intelligence project (`Nihar_ExcelDashboard.xlsx`) built as a **Final Practical Exam Project** on the **Superstore Sales (`train.csv`)** dataset covering **2015–2018**.

It walks through the complete analytics pipeline inside a single, clean, audit-ready workbook:
- 📥 **Raw Data Import** (`9,800` original unmodified records)
- 🧹 **Data Cleaning & Feature Engineering** (`9,799` clean rows + 4 helper formula columns)
- 📑 **Pivot-Style Dynamic Summaries** (7 formula-linked summary tables)
- 🧮 **Advanced Excel Formulas Showcase** (`VLOOKUP`, `INDEX-MATCH`, `IF`, Nested `IF`, `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`)
- 📊 **Interactive Dashboard** (Region & Year dropdown filters, 4 live KPI cards, 3 charts, conditional formatting)
- 📘 **Built-in Documentation** (sheet guide, cleaning log, and user instructions)

---

## 🏆 Key Performance Indicators (KPIs)

| 💵 Total Sales | 📦 Total Order Lines | 🧾 Avg Sale per Item | 🚚 Avg Shipping Days |
| :---: | :---: | :---: | :---: |
| **`$2,261,255.18`** | **`9,799`** | **`$230.76`** | **`4.0 days`** |

> 💡 *All KPI cards on the `Dashboard` sheet dynamically recalculate whenever you change the **Region (`C5`)** or **Year (`F5`)** filter.*

---

## 📂 Workbook Structure

The workbook `Nihar_ExcelDashboard.xlsx` is organized into **6 structured sheets**:

| # | Sheet Name | Task Covered | Description |
| :---: | :--- | :--- | :--- |
| **1** | `Documentation` | Task 7: Documentation | Project overview, sheet index, data cleaning log, and step-by-step usage guide. |
| **2** | `Dashboard` | Tasks 5 & 6: Viz & Dashboard | Interactive Region & Year dropdown filters, 4 KPI cards, 3 charts, summary tables & conditional formatting. |
| **3** | `Pivot_Summary` | Task 3: Pivot Tables | 7 dynamic summary tables (`Region`, `Category`, `Year`, `Segment`, `Ship Mode`, `Cross-Tab`, `Sub-Category`). |
| **4** | `Advanced_Formulas` | Task 4: Advanced Formulas | Live interactive examples of `VLOOKUP`, `INDEX-MATCH`, `IF`, Nested `IF`, `COUNTIFS`, and `SUMIFS`. |
| **5** | `Cleaned_Data` | Task 2: Cleaning & Prep | `9,799` cleaned records with fixed values, formatted dates/currency, and 4 formula helper columns. |
| **6** | `Raw_Data` | Task 1: Dataset Import | Original unmodified `9,800` records from `train.csv` kept for full auditability. |

---

## 🧹 Data Cleaning Log

All transformations were performed on `Cleaned_Data` while keeping `Raw_Data` completely untouched:

| Step | Issue Found in `Raw_Data` | Action Taken in `Cleaned_Data` | Impact |
| :---: | :--- | :--- | :--- |
| **1** | 1 exact duplicate order row (`US-2015-150119`, Row 3407) | Removed duplicate keeping first occurrence | `9,800 → 9,799` clean rows |
| **2** | 11 missing `Postal Code` values (all in Burlington, Vermont) | Filled missing postal codes with `05401` | `0` missing values left |
| **3** | `Order Date` & `Ship Date` stored as `DD/MM/YYYY` text strings | Converted to proper Excel Date format (`YYYY-MM-DD`) | Enables `YEAR()`, sorting & date math |
| **4** | Unformatted decimal values in `Sales` | Rounded to 2 decimals & formatted as currency (`$#,##0.00`) | Clean financial presentation |
| **5** | Missing time & classification columns | Added 4 formula columns (`Order Year`, `Order Month`, `Shipping Days`, `Sales Tier`) | Powers Dashboard & summaries |

### ➕ Helper Formula Columns Added (`Cleaned_Data`)

```excel
Order Year    : =YEAR(C2)
Order Month   : =TEXT(C2,"mmm")
Shipping Days : =D2-C2
Sales Tier    : =IF(R2>=500,"High",IF(R2>=100,"Medium","Low"))
```

---

## 📈 Key Insights & Analytics

### 🌍 Sales by Region

| Region | Total Sales | Order Lines | Avg Sale | Share | Performance Grade |
| :--- | ---: | ---: | ---: | :--- | :---: |
| **West** | `$710,219.60` | `3,140` | `$226.18` | `31.4%` ███████░░░ | 🟢 Excellent *(Target Met)* |
| **East** | `$669,237.42` | `2,784` | `$240.39` | `29.6%` ██████░░░░ | 🟢 Excellent *(Target Met)* |
| **Central** | `$492,646.78` | `2,277` | `$216.36` | `21.8%` ████░░░░░░ | 🟡 Needs Focus *(Below Target)* |
| **South** | `$389,151.38` | `1,598` | `$243.52` | `17.2%` ███░░░░░░░ | 🟡 Needs Focus *(Below Target)* |
| **Total** | **`$2,261,255.18`** | **`9,799`** | **`$230.76`** | **`100.0%`** | — |

### 🏷️ Sales by Category

| Category | Total Sales | Order Lines | Avg Sale | % Share |
| :--- | ---: | ---: | ---: | :--- |
| 💻 **Technology** | `$827,455.86` | `1,813` | `$456.40` | `36.6%` ████████░░ |
| 🪑 **Furniture** | `$728,377.13` | `2,077` | `$350.69` | `32.2%` ███████░░░ |
| 📎 **Office Supplies** | `$705,422.19` | `5,909` | `$119.38` | `31.2%` ██████░░░░ |

### 📅 Yearly Sales Trend (2015–2018)

| Year | Total Sales | Order Lines | Avg Sale | YoY Growth |
| :---: | ---: | ---: | ---: | :---: |
| **2015** | `$479,574.81` | `1,952` | `$245.68` | — |
| **2016** | `$459,435.87` | `2,055` | `$223.57` | 🔻 `-4.2%` |
| **2017** | `$600,192.68` | `2,534` | `$236.86` | 🚀 `+30.6%` |
| **2018** | `$722,051.82` | `3,258` | `$221.62` | 📈 `+20.3%` |

### 🔝 Top 5 Sub-Categories

| Rank | Sub-Category | Total Sales | Order Lines | % of Total |
| :---: | :--- | ---: | ---: | :---: |
| 🥇 | **Phones** | `$327,782.49` | `876` | `14.5%` |
| 🥈 | **Chairs** | `$322,541.35` | `606` | `14.3%` |
| 🥉 | **Storage** | `$219,343.37` | `832` | `9.7%` |
| **4** | **Tables** | `$202,810.62` | `314` | `9.0%` |
| **5** | **Binders** | `$200,028.73` | `1,492` | `8.8%` |

<details>
<summary><b>🔽 Click to View More Summaries (Segments, Ship Modes, Cross-Tab & Sales Tiers)</b></summary>

<br/>

#### 👥 Sales by Customer Segment
| Segment | Total Sales | Order Lines | Avg Sale | % Share |
| :--- | ---: | ---: | ---: | :---: |
| **Consumer** | `$1,148,060.29` | `5,101` | `$225.07` | `50.8%` |
| **Corporate** | `$688,494.02` | `2,953` | `$233.15` | `30.4%` |
| **Home Office** | `$424,700.87` | `1,745` | `$243.38` | `18.8%` |

#### 🚚 Sales by Ship Mode
| Ship Mode | Total Sales | Order Lines | Avg Ship Days | % Share |
| :--- | ---: | ---: | ---: | :---: |
| **Standard Class** | `$1,340,550.03` | `5,858` | `5.0` | `59.3%` |
| **Second Class** | `$449,914.00` | `1,902` | `3.2` | `19.9%` |
| **First Class** | `$345,572.15` | `1,501` | `2.2` | `15.3%` |
| **Same Day** | `$125,219.00` | `538` | `0.0` | `5.5%` |

#### 🗺️ Cross-Tab: Region × Category Sales
| Region | Furniture | Office Supplies | Technology | Row Total |
| :--- | ---: | ---: | ---: | ---: |
| **Central** | `$160,317.44` | `$163,590.15` | `$168,739.19` | `$492,646.78` |
| **East** | `$206,179.96` | `$199,940.90` | `$263,116.56` | `$669,237.42` |
| **South** | `$116,531.47` | `$124,424.72` | `$148,195.19` | `$389,151.38` |
| **West** | `$245,348.26` | `$217,466.42` | `$247,404.92` | `$710,219.60` |

#### 🎯 Sales Tier Breakdown (Nested `IF` + `COUNTIFS` / `SUMIFS`)
| Tier | Rule | Order Lines | Total Sales |
| :--- | :--- | ---: | ---: |
| **High** | `Sales >= $500` | `1,146` | `$1,455,275.58` |
| **Medium** | `$100 <= Sales < $500` | `2,552` | `$614,662.72` |
| **Low** | `Sales < $100` | `6,101` | `$191,316.88` |

</details>

---

## 🧮 Advanced Formulas & Highlights

The `Advanced_Formulas` sheet showcases live, working Excel formulas:

- 🔎 **`VLOOKUP` Interactive Order Lookup** — Select any Order ID in cell `C6` (e.g., `CA-2017-152156`) to auto-retrieve Customer (`Claire Gute`), Segment (`Consumer`), Region (`South`), Category (`Furniture`), and Line Sales (`$261.96`).
- 🧭 **`INDEX-MATCH` Flexible Left-Lookup** — Finds the top single sale and looks left to return the customer & product name (which `VLOOKUP` cannot do):
  - **Highest Single Sale:** `$22,638.48`
  - **Customer:** `Sean Miller`
  - **Product:** `Cisco TelePresence System EX90 Videoconferencing Unit`
  - **Top-Selling Region:** `West`
  - **Top-Selling Sub-Category:** `Phones`
- 🚦 **`IF` & Nested `IF` Grading** — Automatically classifies each region as `Excellent` (`>= $650k`), `Good` (`>= $500k`), or `Needs Focus` (`< $500k`) and checks target achievement (`>= $500k`).
- 📊 **`SUMIFS`, `COUNTIFS` & `AVERAGEIFS`** — Dynamically power every KPI card, filtered dashboard table, and summary pivot table.

---

## 📊 Dashboard Charts

The `Dashboard` sheet visualizes key business trends with **3 dynamic charts**:
1. **📊 Sales by Category** *(Bar Chart)* — Compares Technology, Furniture, and Office Supplies revenue.
2. **📈 Yearly Sales Trend (2015–2018)** *(Line Chart)* — Tracks annual growth and highlights the +30.6% surge in 2017.
3. **🗺️ Sales by Region** *(Bar Chart)* — Year-filtered regional revenue comparison.

---

## 🚀 How to Use the Dashboard

1. 📥 Download and open **`Nihar_ExcelDashboard.xlsx`** in **Microsoft Excel**.
2. Go to the **`Dashboard`** sheet:
   - Click cell **`C5`** to filter by **Region** (`All`, `Central`, `East`, `South`, `West`).
   - Click cell **`F5`** to filter by **Year** (`All`, `2015`, `2016`, `2017`, `2018`).
   - All KPI cards, summary tables, and charts update automatically! ✨
3. Go to the **`Advanced_Formulas`** sheet:
   - Click cell **`C6`** to choose any **Order ID** from the dropdown and test live `VLOOKUP` retrieval.
4. *(Optional)* To add Excel Slicers: click inside `Cleaned_Data` → **Insert → PivotTable** → add a **Region Slicer** and an **Order Date Timeline**.

---

## 🛠️ Tools & Skills Used

- **Microsoft Excel** (Pivot-Style Modeling, Interactive Dropdowns, Data Validation, Conditional Formatting, Charts)
- **Formulas & Functions:** `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `VLOOKUP`, `INDEX`, `MATCH`, `IF`, Nested `IF`, `IFERROR`, `MAX`, `YEAR`, `TEXT`
- **Data Wrangling:** Deduplication, Missing Value Imputation, Date Standardization, Currency Formatting, Feature Engineering

---

## 🤝 Contributing & Feedback

Feel free to ⭐ **star this repository** if you found it helpful, or open an issue for suggestions and improvements!

---

## 👤 Author

<div align="center">

### Made with ❤️ and 📊 by **Nihar Sheladiya**

*Final Practical Exam — Excel Dashboard Project*

<!-- Animated Wave Footer -->
<img src="https://capsule-render.vercel.app/api?type=waving&color=0:217346,50:2F4F6F,100:1B365D&height=120&section=footer&animation=twinkling" width="100%" alt="Footer Wave" />

</div>
