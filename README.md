# ABC Analysis Dashboard

### Youtube Video
Click on the image below to access the video tutorial that explains the concept behind this solution
<div align="center">
  <a href="https://www.youtube.com/watch?v=z9DD0cWlEAg"><img src="https://i.ytimg.com/vi/z9DD0cWlEAg/hqdefault.jpg" alt="I Built a Supply Chain Dashboard in Minutes with Claude Cowork - No Code Required"></a>
</div>

## What Is This?

A self-contained, browser-based dashboard that performs ABC inventory analysis on sales transaction data. It classifies products by revenue contribution (Pareto principle), visualizes the results with interactive charts, and measures demand variability to support inventory planning decisions.

No installation, no server, no coding required — just open the HTML file in a browser.

---

## Files

| File | Description |
|---|---|
| `abc_dashboard.html` | Interactive dashboard (main deliverable) |
| `abc_analysis.xlsx` | Excel workbook with ABC detail, summary, and Pareto chart |
| `pareto_chart.png` | Static Pareto chart image for reports/presentations |
| `transactions.xlsx` | Source data (148,900 transaction rows) |

---

## Architecture & Technical Stack

### Single-File Architecture

The dashboard is a single `.html` file with no external dependencies at runtime beyond two CDN libraries. Everything — data, styles, logic, and charts — is bundled into one portable file that can be shared via email, USB, or any file-sharing platform.

### Technology Stack

| Layer | Technology | Purpose |
|---|---|---|
| **Charts** | [Chart.js 4.5.1](https://www.chartjs.org/) (CDN) | All interactive visualizations — bar, line, doughnut charts |
| **Excel Parsing** | [SheetJS 0.18.5](https://sheetjs.com/) (CDN) | Client-side `.xlsx` and `.csv` file reading for data refresh |
| **Styling** | CSS3 with CSS custom properties | Responsive layout, theming, print support |
| **Logic** | Vanilla JavaScript (ES6) | Dashboard class handling state, filtering, rendering |
| **Data** | JSON embedded in HTML | Pre-aggregated from source Excel via Python/pandas |

### How the Data Pipeline Works

**Initial build (Python, server-side):**

1. Raw transactions are read from `transactions.xlsx` using pandas
2. Turnover is aggregated per item across all stores and days
3. Demand variability (coefficient of variation) is computed per item from daily store-level quantities
4. Items are ranked, cumulative percentages calculated, and ABC classes assigned
5. Pre-aggregated JSON is embedded directly into the HTML file

**Data refresh (JavaScript, client-side):**

1. User uploads a new `.xlsx` or `.csv` file via the browser
2. SheetJS parses the file entirely in-browser (no data leaves the machine)
3. The `processRawRows()` function replicates the full aggregation pipeline in JavaScript — grouping by item, computing turnover shares, cumulative percentages, CV, and ABC classification
4. All charts, KPIs, and the table are rebuilt from the new data

### Dashboard Class Structure

The `Dashboard` class manages the full application state:

- `constructor(data)` — initializes filters, renders all components
- `handleFileUpload(event)` — parses uploaded files and rebuilds the dashboard
- `clearData()` — resets to empty state (useful for demos)
- `filter()` — recomputes ABC classification for a selected product family
- `render()` — orchestrates KPIs, summary cards, all four charts, and the data table
- `exportCSV()` — generates a downloadable CSV of the current ABC classification
- `sort(col)` / `prevPage()` / `nextPage()` — table interactivity

### ABC Classification Logic

1. Aggregate total turnover per item
2. Sort items descending by turnover
3. Compute each item's share of total turnover and running cumulative percentage
4. Classify: **A** (cumulative ≤ 80%), **B** (80–95%), **C** (> 95%)

When a family filter is applied, the classification is recomputed on the filtered subset so that every family gets its own meaningful A/B/C split.

### Demand Variability

The coefficient of variation (CV = standard deviation / mean) is calculated from daily demand per store for each item. Higher CV indicates more erratic demand. This metric is displayed per item in the table and summarized by class in the histogram chart.

---

## How to Use

### Opening the Dashboard

Double-click `abc_dashboard.html` or open it in any modern browser (Chrome, Edge, Firefox, Safari). The dashboard loads instantly with the pre-embedded transaction data.

### Exploring the Analysis

- **KPI cards** at the top show total revenue, item count, quantity, Class A count, and store count
- **ABC summary cards** display item count, turnover share, and average CV per class
- **Pareto chart** shows individual item contributions (bars) with the cumulative line — the classic 80/20 view
- **Turnover donut** breaks down revenue share by A/B/C
- **CV histogram** compares demand variability distributions across classes
- **Family breakdown** shows stacked turnover by product family and class

### Filtering

Use the **Family** dropdown in the header to focus on a specific product family. The entire ABC classification is dynamically recomputed for that family.

### Searching and Sorting the Table

- Type in the **search box** to filter by item name, SKU, or family
- Click any **column header** to sort (click again to reverse)
- Use **Previous/Next** buttons to paginate through the full item list

### Refreshing with New Data

1. Click **"Upload New Data"** in the header (or the large upload button when the dashboard is empty)
2. Select an `.xlsx` or `.csv` file with the same column structure: `SKU`, `ITEM`, `FAMILY`, `CATEGORY`, `STORE`, `DAY`, `QTY`, `TO`
3. The dashboard processes the file in-browser and updates everything automatically
4. A green banner confirms the refresh with row and item counts

All processing happens locally in the browser. No data is sent anywhere.

### Clearing Data (Demo Mode)

Click **"Clear Data"** to remove all loaded data and show an empty state. This is useful for live demos where you want to show the upload-and-analyze workflow from scratch.

### Exporting

Click **"Export ABC"** to download the current classification as a CSV file, ready for use in Excel, Google Sheets, or any other tool.

---

## Data Requirements

The upload expects a tabular file with these columns:

| Column | Type | Description |
|---|---|---|
| `SKU` | Text | Stock-keeping unit reference |
| `ITEM` | Text | Item identifier |
| `FAMILY` | Text | Product family grouping |
| `CATEGORY` | Text | Product category |
| `STORE` | Text | Store identifier |
| `DAY` | Number | Day number or date |
| `QTY` | Number | Quantity sold |
| `TO` | Number | Turnover (revenue amount) |

Column name matching is flexible — the parser also accepts lowercase and common variations like `Turnover` for `TO`.

## Go further

- **The full write-up, with the reasoning behind the code:** [What is Supply Chain Analytics?](https://www.samirsaci.com/what-is-supply-chain-analytics-2/?utm_source=github&utm_medium=readme&utm_campaign=dashboard-claude-cowork)
- **The video:** [I Built a Supply Chain Dashboard in Minutes with Claude Cowork - No Code Required](https://youtu.be/z9DD0cWlEAg)
- **Test what you learned:** the [Supply Science App](https://supply-science.com/?utm_source=github&utm_medium=readme&utm_campaign=dashboard-claude-cowork) has quizzes and video lessons on supply chain analytics, free and in the browser.
- **100+ case studies with their source code:** [samirsaci.com](https://www.samirsaci.com/?utm_source=github&utm_medium=readme&utm_campaign=dashboard-claude-cowork)
