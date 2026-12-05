# 🛒 Blinkit Sales Analysis | Excel • SQL • Python • Power BI

> End-to-end data analysis of Blinkit (last-minute grocery delivery) sales, customer ratings and outlet performance, done with four tools on the same dataset: **Excel, SQL Server, Python and Power BI**.

---

## 📌 Table of Contents

- [Project Overview](#-project-overview)
- [Business Requirement](#-business-requirement)
- [Dataset Description](#-dataset-description)
- [Tools & Technologies](#-tools--technologies)
- [Repository Structure](#-repository-structure)
- [Data Cleaning](#-data-cleaning)
- [KPIs](#-kpis)
- [Analysis Performed](#-analysis-performed)
- [Excel Analysis](#-1-excel-analysis)
- [SQL Analysis](#-2-sql-analysis)
- [Python Analysis](#-3-python-analysis)
- [Power BI Dashboard](#-4-power-bi-dashboard)
- [Key Insights](#-key-insights)
- [Recommendations](#-recommendations)
- [How to Run](#-how-to-run)
- [Skills Demonstrated](#-skills-demonstrated)
- [Author](#-author)

---

## 📖 Project Overview

- Analyses **8,523 item-level sales records** from Blinkit outlets across 3 city tiers.
- Goal: understand **sales performance, customer satisfaction and outlet/inventory distribution**, and find areas to optimise.
- The same business questions are answered with **four tools**, so results can be cross-checked and the tools compared:
  - **Excel** – pivot tables, KPI cards, charts, slicers
  - **SQL (SQL Server / T-SQL)** – data cleaning and KPI/aggregation queries
  - **Python (Pandas, Matplotlib, Seaborn)** – cleaning, KPIs and visualisation in a Jupyter notebook
  - **Power BI** – interactive, filterable dashboard
- All four approaches use the same cleaning rules and KPI definitions, so the headline numbers match.

---

## 🎯 Business Requirement

- Conduct a comprehensive analysis of Blinkit's **sales performance, customer satisfaction and inventory distribution**.
- Use KPIs and visualisations to **identify key insights and opportunities for optimisation**.

### KPI requirements
- **Total Sales** – overall revenue generated from all items sold
- **Average Sales** – average revenue per sale
- **Number of Items** – total count of items sold
- **Average Rating** – average customer rating for items sold

### Granular requirements (charts)
- **Total Sales by Fat Content** – impact of fat content on sales, plus how Avg Sales, No. of Items and Avg Rating vary
- **Total Sales by Item Type** – which product categories perform best
- **Fat Content by Outlet for Total Sales** – sales across outlet tiers segmented by fat content
- **Total Sales by Outlet Establishment** – how the outlet's establishment year relates to sales
- **Percentage of Sales by Outlet Size** – relationship between outlet size and sales
- **Sales by Outlet Location** – geographic (tier-wise) distribution of sales
- **All Metrics by Outlet Type** – Total Sales, Avg Sales, No. of Items, Avg Rating (and Item Visibility) for every outlet type

---

## 🗂️ Dataset Description

- **File:** `BlinkIT_Grocery_Data.xlsx` (sheet: `BlinkIT Grocery Data`)
- **Size:** 8,523 rows × 13 columns
- **Coverage:** 10 outlets, 1,559 unique items, 16 item types

| Column | Description |
|---|---|
| `Sr No.` | Row number |
| `Item Identifier` | Unique product ID |
| `Item Type` | Product category (e.g. Fruits and Vegetables, Snack Foods, Dairy) |
| `Item Fat Content` | Low Fat / Regular |
| `Item Weight` | Weight of the item |
| `Item Visibility` | Share of display area allotted to the item in the outlet |
| `Outlet Identifier` | Unique outlet ID |
| `Outlet Establishment Year` | Year the outlet was established |
| `Outlet Size` | Small / Medium / High |
| `Outlet Location Type` | Tier 1 / Tier 2 / Tier 3 |
| `Outlet Type` | Grocery Store / Supermarket Type1 / Type2 / Type3 |
| `Sales` | Sales value of the item |
| `Rating` | Customer rating |

**Data quality notes**
- `Item Fat Content` had inconsistent labels (e.g. `low fat`, `LF`, `reg`).
- `Item Weight` has **1,463 missing values**; it is not used in any KPI, so it was left as-is.
- No missing values in `Sales`, `Rating` or any outlet column.

---

## 🧰 Tools & Technologies

- **Microsoft Excel** – Pivot Tables, Pivot Charts, Slicers, dashboard sheet
- **SQL Server (T-SQL)** – `UPDATE ... CASE`, aggregations, `PIVOT`, window functions (`SUM() OVER()`), `CAST`, `ISNULL`
- **Python 3** – Pandas, NumPy, Matplotlib, Seaborn (Jupyter / Google Colab)
- **Power BI Desktop** – data model, DAX measures, interactive visuals, slicers, bookmarks/buttons
- **PowerPoint** – business requirement documentation
- **Git & GitHub** – version control

---

## 📁 Repository Structure

```
Blinkit-Data-Analysis/
│
├── data/
│   └── BlinkIT_Grocery_Data.xlsx          # Raw dataset (+ Excel pivot/dashboard sheets)
│
├── excel/
│   └── BlinkIT_Grocery_Data.xlsx          # Excel analysis & dashboard
│
├── sql/
│   └── Query_Doc.docx                     # All SQL queries with explanations
│
├── python/
│   └── Blinkitdataanalysis.ipynb          # Python analysis notebook
│
├── powerbi/
│   ├── blinkit_data_analysis.pbit         # Power BI template
│   └── blinkit_data_analysis.pdf          # Dashboard export
│
├── docs/
│   └── Blinkit_Analysis.pptx              # Business requirements presentation
│
└── README.md
```

---

## 🧹 Data Cleaning

- **Problem:** the same category was written in multiple ways in `Item Fat Content`:
  - `LF`, `low fat` → should be **Low Fat**
  - `reg` → should be **Regular**
- **Why it matters:** inconsistent labels split one category into several, which breaks grouping, filtering and totals.
- **Fix applied in every tool:**
  - **SQL**
    ```sql
    UPDATE blinkit_data
    SET Item_Fat_Content =
        CASE
            WHEN Item_Fat_Content IN ('LF', 'low fat') THEN 'Low Fat'
            WHEN Item_Fat_Content = 'reg' THEN 'Regular'
            ELSE Item_Fat_Content
        END;
    ```
  - **Python**
    ```python
    df['Item Fat Content'] = df['Item Fat Content'].replace(
        {'LF': 'Low Fat', 'low fat': 'Low Fat', 'reg': 'Regular'}
    )
    ```
  - **Excel / Power BI:** standardised using find & replace / Power Query replace values.
- **Validation:** `SELECT DISTINCT Item_Fat_Content FROM blinkit_data;` / `df['Item Fat Content'].unique()` → only `Low Fat` and `Regular` remain.

---

## 📊 KPIs

| KPI | Value | Definition |
|---|---|---|
| **Total Sales** | **$1.20M** | Sum of `Sales` |
| **Average Sales** | **$141** | Mean of `Sales` per item record |
| **No. of Items** | **8,523** | Count of records |
| **Average Rating** | **3.9** | Mean of `Rating` |

**Power BI DAX measures**
```DAX
Total Sales  = SUM('BlinkIT Grocery Data'[Sales])
Avg Sales    = AVERAGE('BlinkIT Grocery Data'[Sales])
No of Items  = COUNTROWS('BlinkIT Grocery Data')
Avg Rating   = AVERAGE('BlinkIT Grocery Data'[Rating])
```

---

## 🔍 Analysis Performed

- Total Sales by Fat Content
- Total Sales by Item Type
- Fat Content by Outlet Location (Tier) for Total Sales
- Total Sales by Outlet Establishment Year
- Percentage of Sales by Outlet Size
- Sales by Outlet Location Type
- All Metrics by Outlet Type (Total Sales, Avg Sales, No. of Items, Avg Rating, Item Visibility)

---

## 📗 1. Excel Analysis

- Imported the raw data into the `BlinkIT Grocery Data` sheet and cleaned `Item Fat Content`.
- Built **Pivot Tables** for each KPI and each chart requirement (a `Sheets Design` sheet documents the layout).
- Created **KPI cards** for Total Sales, Average Sales, Number of Items and Average Rating.
- Built **Pivot Charts**:
  - Donut chart – sales by fat content and by outlet size
  - Bar chart – sales by item type
  - Clustered bar – fat content by outlet tier
  - Line chart – sales by outlet establishment year
  - Funnel/bar – sales by outlet location
- Added **Slicers** (Outlet Location Type, Outlet Size, Outlet Type, Outlet Identifier, Item Type) to filter the whole dashboard.
- Combined everything into a single interactive **Dashboard** sheet.

---

## 🗄️ 2. SQL Analysis

- Dataset loaded into a SQL Server table named `blinkit_data`.
- All queries are documented, with explanations, in `Query_Doc.docx`.

### A. KPIs
```sql
-- Total Sales (in millions)
SELECT CAST(SUM(Total_Sales) / 1000000.0 AS DECIMAL(10,2)) AS Total_Sales_Million FROM blinkit_data;

-- Average Sales
SELECT CAST(AVG(Total_Sales) AS INT) AS Avg_Sales FROM blinkit_data;

-- Number of Items
SELECT COUNT(*) AS No_of_Orders FROM blinkit_data;

-- Average Rating
SELECT CAST(AVG(Rating) AS DECIMAL(10,1)) AS Avg_Rating FROM blinkit_data;
```

### B. Total Sales by Fat Content
```sql
SELECT Item_Fat_Content, CAST(SUM(Total_Sales) AS DECIMAL(10,2)) AS Total_Sales
FROM blinkit_data
GROUP BY Item_Fat_Content;
```

### C. Total Sales by Item Type
```sql
SELECT Item_Type, CAST(SUM(Total_Sales) AS DECIMAL(10,2)) AS Total_Sales
FROM blinkit_data
GROUP BY Item_Type
ORDER BY Total_Sales DESC;
```

### D. Fat Content by Outlet for Total Sales (PIVOT)
```sql
SELECT Outlet_Location_Type,
       ISNULL([Low Fat], 0) AS Low_Fat,
       ISNULL([Regular], 0) AS Regular
FROM (
    SELECT Outlet_Location_Type, Item_Fat_Content,
           CAST(SUM(Total_Sales) AS DECIMAL(10,2)) AS Total_Sales
    FROM blinkit_data
    GROUP BY Outlet_Location_Type, Item_Fat_Content
) AS SourceTable
PIVOT (SUM(Total_Sales) FOR Item_Fat_Content IN ([Low Fat], [Regular])) AS PivotTable
ORDER BY Outlet_Location_Type;
```
- The subquery aggregates sales per tier and fat content.
- `PIVOT` turns fat content values into columns.
- `ISNULL` replaces missing combinations with `0`.

### E. Total Sales by Outlet Establishment Year
```sql
SELECT Outlet_Establishment_Year, CAST(SUM(Total_Sales) AS DECIMAL(10,2)) AS Total_Sales
FROM blinkit_data
GROUP BY Outlet_Establishment_Year
ORDER BY Outlet_Establishment_Year;
```

### F. Percentage of Sales by Outlet Size (window function)
```sql
SELECT Outlet_Size,
       CAST(SUM(Total_Sales) AS DECIMAL(10,2)) AS Total_Sales,
       CAST(SUM(Total_Sales) * 100.0 / SUM(SUM(Total_Sales)) OVER() AS DECIMAL(10,2)) AS Sales_Percentage
FROM blinkit_data
GROUP BY Outlet_Size
ORDER BY Total_Sales DESC;
```

### G. Sales by Outlet Location
```sql
SELECT Outlet_Location_Type, CAST(SUM(Total_Sales) AS DECIMAL(10,2)) AS Total_Sales
FROM blinkit_data
GROUP BY Outlet_Location_Type
ORDER BY Total_Sales DESC;
```

### H. All Metrics by Outlet Type
```sql
SELECT Outlet_Type,
       CAST(SUM(Total_Sales) AS DECIMAL(10,2)) AS Total_Sales,
       CAST(AVG(Total_Sales) AS DECIMAL(10,0)) AS Avg_Sales,
       COUNT(*) AS No_Of_Items,
       CAST(AVG(Rating) AS DECIMAL(10,2)) AS Avg_Rating,
       CAST(AVG(Item_Visibility) AS DECIMAL(10,2)) AS Item_Visibility
FROM blinkit_data
GROUP BY Outlet_Type
ORDER BY Total_Sales DESC;
```

> **Note:** the SQL table uses the column name `Total_Sales`, whereas the Excel/Python source column is `Sales`.

---

## 🐍 3. Python Analysis

- **Notebook:** `Blinkitdataanalysis.ipynb` (runs in Jupyter or Google Colab)
- **Libraries:** `numpy`, `pandas`, `matplotlib`, `seaborn`

### Workflow
- **Import data** – `pd.read_excel('BlinkIT Grocery Data.xlsx')`
- **Explore data** – `df.head()`, `df.shape`, `df.columns`, `df.dtypes`
- **Clean data** – standardise `Item Fat Content` labels
- **Calculate KPIs** – total sales, average sales, item count, average rating
- **Visualise** – one chart per business requirement:

| Business question | Python approach | Chart |
|---|---|---|
| Sales by fat content | `groupby('Item Fat Content')` | Pie chart |
| Sales by item type | `groupby('Item Type')` + sort | Bar chart with data labels |
| Fat content by outlet tier | `groupby([...]).unstack()` | Grouped bar chart |
| Sales by establishment year | `groupby('Outlet Establishment Year')` | Line chart with markers |
| Sales by outlet size | `groupby('Outlet Size')` | Pie chart (with %) |
| Sales by outlet location | `groupby('Outlet Location Type')` | Seaborn horizontal bar chart |

---

## 📈 4. Power BI Dashboard

- **Files:** `blinkit_data_analysis.pbit` (template) and `blinkit_data_analysis.pdf` (export)
- **Data model:** one fact table (`BlinkIT Grocery Data`) plus a `Metrics` field-parameter table used by the metric-switch buttons.
- **Theme:** Blinkit-inspired yellow and green.

### Dashboard components
- **Filter panel (left):**
  - Outlet Location Type
  - Outlet Size
  - Outlet Type
  - Outlet Identifier
  - Item Type
- **KPI cards:** Total Sales, Avg Sales, No. of Items, Avg Rating (with icons)
- **Metric selector buttons:** Total Sales / Avg Sales / No. of Items / Avg Rating – switches the charts below
- **Charts:**
  - **Fat Content** – donut chart
  - **Fat by Outlet** – clustered bar by tier
  - **Item Type** – bar chart (16 categories)
  - **Outlet Establishment** – area/line chart by year
  - **Outlet Size** – donut chart
  - **Outlet Location** – funnel chart by tier
  - **Outlet Type** – table with conditional-colour formatting (Total Sales, No. of Items, Avg Sales, Avg Rating, Item Visibility)

### Dashboard preview
<!-- Add a screenshot of the dashboard here -->
```
![Blinkit Dashboard](powerbi/dashboard.png)
```

---

## 💡 Key Insights

**Fat content**
- **Low Fat** items generate about **$776K (~65%)** of sales, versus **$425K (~35%)** for **Regular** items.

**Item type**
- **Fruits & Vegetables** (~$0.18M) and **Snack Foods** (~$0.18M) are the top two categories, followed by **Household** (~$0.14M) and **Frozen Foods** (~$0.12M).
- **Seafood**, **Breakfast** and **Starchy Foods** are the lowest performers.

**Outlet location**
- **Tier 3** cities lead with about **$472K**, followed by **Tier 2 ($393K)** and **Tier 1 ($336K)**.
- Low-fat items outsell regular items in every tier.

**Outlet size**
- **Medium** outlets contribute the most (~$508K), followed by **Small (~$445K)** and **High (~$249K)**.

**Outlet type**
- **Supermarket Type1** dominates with about **$787K (~65% of sales)** and 5,577 items.
- Grocery Store, Supermarket Type2 and Type3 each contribute roughly $130K–$152K.
- Average sales per item (~$140–142) and average rating (3.9) are **almost identical across outlet types**, so the difference in total sales comes from **volume**, not price or satisfaction.
- Grocery Stores have the highest item visibility (0.10) versus 0.06 elsewhere, but do not convert that into higher sales.

**Establishment year**
- Sales are fairly flat (~$130K per year) for most establishment years, with a clear **peak of about $205K for outlets established in 2018** and a low of ~$78K for the earliest year.

**Customer satisfaction**
- Average rating is **3.9 / 5**, with little variation across segments.

---

## ✅ Recommendations

- **Prioritise Low Fat** product ranges, since they drive roughly two-thirds of revenue.
- **Double down on Fruits & Vegetables and Snack Foods** and review whether low-selling categories (Seafood, Breakfast, Starchy Foods) need better promotion or should be rationalised.
- **Expand Tier 2 / Tier 3 presence** – these tiers already produce the most sales.
- **Investigate why Tier 1 trails**, for example competition or pricing.
- **Study the 2018 outlet cohort** to learn what drove their stronger performance and replicate it.
- **Review item-visibility strategy** in Grocery Stores, where higher visibility does not translate into more sales.
- **Work on improving ratings** beyond 3.9 with quality and delivery initiatives.

---

## ▶️ How to Run

### Excel
- Open `BlinkIT_Grocery_Data.xlsx` and go to the **Dashboard** sheet; use the slicers to filter.

### SQL
- Create a database in SQL Server and import the data into a table named `blinkit_data`
  (SQL Server Import and Export Wizard → Excel source).
- Run the queries from `Query_Doc.docx` in order (cleaning first, then KPIs and charts).

### Python
```bash
git clone https://github.com/<your-username>/Blinkit-Data-Analysis.git
cd Blinkit-Data-Analysis
pip install numpy pandas matplotlib seaborn openpyxl jupyter
jupyter notebook python/Blinkitdataanalysis.ipynb
```
- Update the file path in the `pd.read_excel(...)` cell to point to your local copy of the dataset.

### Power BI
- Open `blinkit_data_analysis.pbit` in **Power BI Desktop**.
- When prompted, point the data source to `BlinkIT_Grocery_Data.xlsx` and click **Load**.

---

## 🧠 Skills Demonstrated

- Data cleaning and standardisation
- KPI definition and business-requirement analysis
- SQL: aggregation, `CASE`, `PIVOT`, window functions
- Python data analysis and visualisation
- Excel pivot tables and dashboards
- Power BI data modelling, DAX and interactive dashboard design
- Data storytelling and insight generation

---

## 👤 Author

- **Name:** _Your Name_
- **LinkedIn:** _your-linkedin-url_
- **GitHub:** _your-github-url_
- **Email:** _your-email_

⭐ If you found this project useful, please consider giving the repository a star!
