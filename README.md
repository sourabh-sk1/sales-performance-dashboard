# Sales Performance Dashboard

An interactive sales analytics web application built in Python and SVG/HTML5 on top of a multi-table Excel dataset (`report.xlsx`).

## Overview

This project transforms 7,991 historical sales orders (2017-2019) across 45 Indian cities, 50 customers, 15 products, and 3 sales channels into executive KPIs, year-over-year (YoY) comparisons, and interactive cross-filtered visualizations.

### Key Capabilities

- **Executive KPI Tracking:** Total Sales, Products Sold, Order Volume, Total Profit, Profit Margin percentage, and Prior-Year (PY / LY) YoY growth indicators.
- **Interactive Slicers and Cross-Filtering:** Filter dynamically by Year, Month, City, Product Name, and Sales Channel, or click directly on bars, donut slices, and channel markers to cross-filter the dashboard.
- **Two Analytical Views:**
  - **Sales Dashboard:** Product CY vs. PY combo chart, Monthly sales trendline, Top 5 Cities breakdown, Channel profit and margin analysis, and Top 10 Customers comparison.
  - **Detailed Analytics:** 100% stacked product CY/PY mix, multi-year monthly line trajectory, Channel profit comparison, and a searchable, sortable Customer Performance table.
- **Zero-Dependency Local Server:** Reads directly from `report.xlsx` using Python's standard library (`zipfile` and `xml.etree.ElementTree`) with live workbook reload support via the UI or `/api/reload`.

---

## Dashboard Previews

The screenshots below are captured from the custom web dashboard (`app.py` and `templates/index.html`).

### 1. Sales Dashboard Overview

![Sales Dashboard Overview](screenshots/sales-dashboard-overview.png)

### 2. Detailed Analytics and Customer Breakdown

![Detailed Analytics View](screenshots/detailed-analytics.png)

### 3. Filtered View (2019 - Mumbai)

![Filtered Dashboard View](screenshots/filtered-view.png)

---

## Dataset Summary

The workbook `report.xlsx` is a **sample/synthetic** multi-table dataset structured as a star schema:

| Worksheet | Records | Description |
| --- | --- | --- |
| `Sales Orders` | 7,991 | Sample order numbers, order/ship dates, quantities, unit selling prices, unit costs, and channels |
| `Customers` | 50 | Sample customer master index and account names |
| `Regions` | 100 | 45 Indian cities with locality/suburb, 6-digit PIN code, coordinates, and street address (substituted into the sample dataset for localization) |
| `Products` | 15 | Sample product catalog index and names (`Product 1` - `Product 15`) |

> **Note on Sample Data:** The Indian cities, localities, PIN codes, and coordinates in the `Regions` sheet were substituted into an existing sample sales dataset (`report.xlsx`) for demonstration purposes. The revenue, order, and profit numbers do not represent real Indian market sales.

### Observed Aggregate Highlights

- **Total Sales (2017-2019):** `$154.57M` across `67,579` units sold (`7,991` orders)
- **Total Profit:** `$57.79M` (`37.4%` overall profit margin)
- **2019 vs. 2018 YoY Performance:** Sales down `9.2%` (`$48.53M` in 2019 vs. `$53.46M` in 2018); Profit down `7.4%` (`$18.32M` in 2019 vs. `$19.79M` in 2018)
- **Top 5 Cities by Revenue (Sample):** Delhi (`$11.53M`), Mumbai (`$11.49M`), Bengaluru (`$11.19M`), Hyderabad (`$9.76M`), and Pune (`$7.75M`)
- **Channel Mix:** Wholesale (`37.0%` margin), Distributor (`37.6%` margin), and Export (`38.1%` margin)

---

## Project Structure

```text
.
├── app.py                     # Zero-dependency Python HTTP server and analytics engine
├── templates/
│   └── index.html             # Single-page interactive SVG/HTML5 dashboard UI
├── report.xlsx                # Source Excel dataset (star-schema tables)
├── images/                    # KPI card icon assets
├── screenshots/               # Web dashboard preview screenshots
├── .gitignore                 # Git ignore rules
└── README.md                  # Project documentation
```

---

## Analytical Formulas

All calculations are implemented in Python inside `app.py`, with YoY growth dividing the period-over-period variance by the prior-year baseline (`Sales PY` or `Profit LY`):

```text
Sales = SUM(Order Quantity * Unit Selling Price)
Sales PY = Prior-Year Sales
Sales vs PY = Sales - Sales PY
Sales vs PY % = (Sales - Sales PY) / Sales PY

Profit = SUM(Order Quantity * (Unit Selling Price - Unit Cost))
Profit LY = Prior-Year Profit
Profit vs LY = Profit - Profit LY
Profit vs LY % = (Profit - Profit LY) / Profit LY

Profit Margin = Profit / Sales
```

---

## Getting Started

**Prerequisites:** Python 3.9 or newer (no third-party packages required).

1. Clone the repository:
   ```bash
   git clone https://github.com/sourabh-sk1/sales-performance-dashboard.git
   cd sales-performance-dashboard
   ```
2. Start the local server:
   ```bash
   python3 app.py
   ```
3. Open your browser at:
   ```text
   http://127.0.0.1:8050
   ```
4. Optional environment variables and query parameters:
   - `HOST` (default: `127.0.0.1`), `PORT` (default: `8050`)
   - Deep-link views via URL query parameters (for example, `/?tab=page2` or `/?year=2019&city=Mumbai`).

---

## HTTP API Reference

| Endpoint | Method | Description |
| --- | --- | --- |
| `/` | `GET` | Serves the interactive dashboard UI |
| `/api/dashboard` | `GET` | Returns KPIs, filter options, and chart series (`year`, `month`, `city`, `product`, `channel` query params) |
| `/api/reload` | `GET` | Reloads `report.xlsx` into memory without restarting the server |
| `/api/health` | `GET` | Returns server status and loaded record count |

---

## Credits and Attribution

- **Original Dataset and Icons:** The base `report.xlsx` workbook (`Sales Orders`, `Customers`, and `Products` sheets, originally compiled by Divyansh Khandelwal) and the KPI card icon assets (`images/1.png` - `images/4.png`) are adapted from the open-source [Sales-Data-Visualization](https://github.com/sdlk4/Sales-Data-Visualization) repository.
- **Custom Implementation and Modifications:**
  - Custom Python analytics server (`app.py`) and interactive SVG/HTML5 dashboard UI (`templates/index.html`) written for this project.
  - Corrected YoY growth percentage formulas (`(CY - PY) / PY`) across both documentation and backend calculations.
  - Substituted 45 Indian cities, localities, 6-digit PIN codes, and coordinates into the sample `Regions` worksheet of `report.xlsx` for localization/demonstration purposes (not real Indian sales data).

---

## Author

**Sourabh Kumar**
