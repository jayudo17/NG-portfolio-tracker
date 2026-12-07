# NGN Multi-Asset Portfolio Tracker

A comprehensive, institutional-grade Nigerian multi-asset portfolio tracker built in Microsoft Excel. Designed to monitor investment performance, asset allocation, income generation, and risk-adjusted returns across **NGX Equities**, **Real Estate Investment Trusts (REITs)**, **Nigerian Treasury Bills (T-Bills)**, and **Federal Government of Nigeria (FGN) Sovereign Bonds**, benchmarked against the **NGX All-Share Index (ASI)**.

---

## Project Overview

Rather than evaluating raw investment gains in isolation, this model incorporates modern portfolio theory metrics—such as annualized volatility, maximum drawdown, tracking error, and the Sharpe ratio—to assess true risk-adjusted performance and active return over a 13-month historical tracking window (`October 2025 – November 2026`).

---

## Workbook Architecture

The Excel workbook (`NGN_Multi_Asset_Portfolio_Tracker.xlsx`) is organized into four interconnected worksheets:

### 1. `Market Data`
* **Asset Master Table:** Stores ticker symbols, full asset names, asset classes, and annual dividend/coupon yields for 8 Nigerian securities (`MTNN`, `DANGCEM`, `GTCO`, `ZENITHBANK`, `STANBIC`, `UHOMREIT`, `NTB-364D`, and `FGN-2034`).
* **Historical Price & Index Series:** Tracks monthly closing prices (in `₦`) for equities/REITs and index values for fixed-income instruments alongside the `NGX ASI` benchmark from October 2025 to November 2026.

<img width="1806" height="298" alt="market-data" src="https://github.com/user-attachments/assets/838d4bab-f817-43ab-a777-4ff1818b0068" />

### 2. `Holdings Tracker`
* **Position & Valuation Engine:** Dynamically pulls current prices and dividend yields via `XLOOKUP` to compute market value, cost basis (`₦10,000,000` initial capital), portfolio weights, unrealized gains/losses, simple returns, and estimated annual income.
* **Asset Class Roll-Up:** Uses `SUMIFS` to aggregate total market valuation and allocation percentages across asset classes (`Equity`, `T-Bill`, `Bond`, `REIT`).

<img width="1837" height="327" alt="Screenshot 2026-12-07 170329" src="https://github.com/user-attachments/assets/fe4dd911-5852-4764-9d9c-98fbe8b82d43" />

### 3. `Risk and Returns`
* **Monthly Return Matrix:** Computes periodic returns across all 8 holdings, weighted monthly portfolio returns, and benchmark returns.
* **Wealth & Drawdown Tracking:** Models a Cumulative Wealth Index (Base = 100), running peaks, and periodic drawdowns to pinpoint maximum peak-to-trough decline.
* **Performance & Risk Summary:** Calculates arithmetic mean monthly return, Compound Annual Growth Rate (CAGR), monthly/annualized volatility, active return, annualized tracking error, and the annualized Sharpe ratio (using a `19.50%` risk-free rate).

<img width="1870" height="317" alt="Screenshot 2026-12-07 170521" src="https://github.com/user-attachments/assets/d6a3b91e-a98c-44ae-a4eb-8623be09a7a1" />

### 4. `Dashboard`
* **Executive KPI Cards:** Highlights headline figures including Total Portfolio Value, Total Unrealized Gain, Annualized Return (CAGR), Annualized Volatility, Maximum Drawdown, and Estimated Annual Income.
* **Interactive PivotTable & Charts:** Summarizes market value and unrealized gains/losses grouped by asset class and individual ticker, paired with visual charts for portfolio reporting.

<img width="1787" height="526" alt="Screenshot 2026-12-07 170612" src="https://github.com/user-attachments/assets/5d92aa17-1876-42b9-a754-5d26b035456b" />

---

## Portfolio Snapshot & Key Metrics

| Metric | Value | Notes |
| :--- | :--- | :--- |
| **Initial Cost Basis** | `₦10,000,000.00` | Deployed across 8 multi-asset holdings |
| **Current Portfolio Value** | `₦14,126,574.56` | As of November 30, 2026 |
| **Total Unrealized Gain** | `₦4,126,574.56` | `+41.27%` cumulative simple return |
| **Estimated Annual Income** | `₦1,629,481.59` | Projected dividends & fixed-income coupons |
| **Annualized Return (CAGR)** | `61.77%` | vs. `20.88%` NGX ASI benchmark return |
| **Annualized Active Return** | `+40.89%` | Outperformance over the NGX ASI benchmark |
| **Annualized Volatility** | `13.57%` | Derived from monthly return standard deviation (`3.92%`) |
| **Maximum Drawdown** | `-2.72%` | Peak-to-trough decline across the tracking period |
| **Tracking Error (Annualized)** | `7.53%` | Volatility of monthly active returns |
| **Annualized Sharpe Ratio** | `3.12` | Benchmarked against a `19.50%` risk-free rate (`NTB-364D` yield) |

### Asset Allocation Breakdown

| Asset Class | Tickers Included | Market Value (`₦`) | Portfolio Weight |
| :--- | :--- | :--- | :--- |
| **Equities** | `DANGCEM`, `MTNN`, `STANBIC`, `GTCO`, `ZENITHBANK` | `₦8,043,296.99` | `56.94%` |
| **Treasury Bills** | `NTB-364D` (364-Day Nigerian Treasury Bill) | `₦3,524,821.34` | `24.95%` |
| **Sovereign Bonds** | `FGN-2034` (FGN 10-Year Sovereign Bond) | `₦2,321,124.61` | `16.43%` |
| **REITs** | `UHOMREIT` (UH Real Estate Investment Trust) | `₦237,331.62` | `1.68%` |
| **Total** | **8 Holdings** | **`₦14,126,574.56`** | **`100.00%`** |

---

## Skills & Financial Concepts Demonstrated

* **Excel Modeling & Lookups:** Dynamic price and yield retrieval using `XLOOKUP`, conditional aggregation with `SUMIFS`, and structured data modeling.
* **Data Summarization & Visualization:** Multi-level PivotTables grouping holdings by asset class and ticker, alongside clean executive dashboard visuals.
* **Financial Mathematics:** Time-series return calculation, geometric compounding (CAGR), annualized volatility scaling ($\sigma 	imes \sqrt{12}$), running peak drawdown analysis, tracking error, and Sharpe ratio modeling.

---

## How to Use

1. Download `NGN_Multi_Asset_Portfolio_Tracker.xlsx` from this repository.
2. Open the file in **Microsoft Excel** (Excel 2021 or Microsoft 365 recommended for full `XLOOKUP` support).
3. Update monthly closing prices in the `Market Data` tab or adjust position quantities in `Holdings Tracker`—all risk metrics, PivotTables (via **Data > Refresh All**), and dashboard KPIs will update automatically.
