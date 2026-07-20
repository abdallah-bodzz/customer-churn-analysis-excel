# Analyzing Customer Churn — Excel Case Study

A complete churn analysis built in Microsoft Excel using PivotTables, calculated columns, and a fully interactive dashboard. This is the Excel counterpart to a Power BI version, but without drag‑and‑drop visuals. Every number was deliberately constructed, which forced cleaner thinking throughout.

**Dataset**: 6,687 customers from Databel, a fictitious telecom.  
**Churn rate**: 26.86% (1,796 customers lost).  
**Goal**: Identify the root drivers and recommend actionable interventions.

This project was completed as part of the [Analyzing Customer Churn in Excel](https://www.datacamp.com/courses/case-study-analyzing-customer-churn-in-excel) case study on DataCamp.

---

## Dashboard Overview

![Dashboard](assets/screenshots/Dashboard.png)

The dashboard consolidates all KPIs and segment breakdowns. Start here for a high‑level view.

---

## Workbook Structure

The workbook contains six sheets, each with a distinct role:

| Sheet | Purpose |
|-------|---------|
| `Customers` | Raw data (6,687 rows × 30 columns) |
| `Aggregate` | Grouped data layer that feeds the PivotTables |
| `Customer Pivots` | Churn reasons and category summaries |
| `Churn Analysis` | Cross‑tabulations by age, contract, data plan, and geography |
| `Over View` | Summary KPIs and state‑level churn table |
| `Dashboard` | Final visual dashboard |

---

## Key Metrics

| Metric | Value |
|--------|-------|
| Total Customers | 6,687 |
| Churned Customers | 1,796 |
| Churn Rate | **26.86%** |
| Avg Monthly Charge | $31.04 |
| Avg Account Length | 32.4 months |
| Avg Monthly GB Download | 6.68 GB |
| Avg Customer Service Calls | 0.91 |

---

## Analysis Breakdown

### 1. Churn by Reason

![Customer Pivots](assets/screenshots/Customer-Pivots.png)

Top reasons (as percentage of all churned customers):

| Reason | Share |
|--------|-------|
| Competitor made better offer | **16.87%** |
| Competitor had better devices | **16.54%** |
| Attitude of support person | 11.30% |
| Don't know | 6.85% |
| Competitor offered more data | 6.12% |
| Competitor offered higher download speeds | 5.29% |
| Price too high | 4.12% |
| Product dissatisfaction | 4.06% |
| Network reliability | 3.84% |

Within the **Competitor** category specifically:
- Better offer: 37.6%
- Better devices: 36.9%
- More data: 13.7%
- Higher download speeds: 11.8%

### 2. Churn by Category

| Category | Churned Customers |
|----------|-------------------|
| Competitor | 207 |
| Attitude | 84 |
| Dissatisfaction | 70 |
| Price | 56 |
| Other | 47 |

Competitor pressure accounts for **nearly half** of all explained churn.

### 3. Churn by Age Group

| Age Group | Churn Rate |
|-----------|------------|
| Under 30 | 23.0% |
| Other (30–64) | 24.7% |
| Senior (65+) | **38.2%** |

Detailed age bands:

| Age Band | Customers | Churn Rate |
|----------|-----------|------------|
| 19–28 | 1,093 | 22.0% |
| 29–38 | 1,234 | 24.2% |
| 39–48 | 1,318 | 25.0% |
| 49–58 | 1,123 | 25.0% |
| 59–68 | 1,074 | 27.9% |
| 69–78 | 603 | **39.8%** |
| 79–88 | 242 | **43.8%** |

Churn rises steadily with age. The oldest segment (79–88) loses nearly half its customers.

### 4. Churn by Contract Type

| Contract | Customers | Churned | Churn Rate |
|----------|-----------|---------|------------|
| Month‑to‑Month | 571 | 423 | **74.1%** |
| One Year | 285 | 34 | 11.9% |
| Two Year | 371 | 12 | **3.2%** |

Month‑to‑month contracts are the most dangerous segment. Two‑year contracts churn at 3.2%, which is 20× lower than month‑to‑month.

Even long‑tenured month‑to‑month customers leave at high rates:

| Account Length | Month‑to‑Month Churn |
|----------------|----------------------|
| 1–12 months | **81.7%** |
| 13–24 months | 72.6% |
| 25–36 months | 71.8% |
| 37–48 months | 73.9% |
| 49–60 months | 47.4% |
| 61–72 months | 43.5% |

### 5. Churn by Data Plan & Consumption

![Churn Analysis](assets/screenshots/Churn-Analysis.png)

| Unlimited Plan | Churn Rate |
|----------------|------------|
| No | **16.1%** |
| Yes | **32.1%** |

Usage‑level breakdown:

| Consumption | No Unlimited Plan | With Unlimited Plan |
|-------------|-------------------|---------------------|
| Less than 5 GB | 12.3% | **34.7%** |
| 5–10 GB | 31.9% | 33.6% |
| 10+ GB | 27.5% | 27.7% |

Low‑usage customers on unlimited plans churn at 34.7%. They are overpaying for data they never use.

### 6. Churn by International Plan

| Intl Plan | Not Calling Internationally | Calling Internationally |
|-----------|-----------------------------|-------------------------|
| No | 20.0% | 40.3% |
| Yes | **71.2%** | **7.6%** |

The 71.2% rate is the most extreme finding. Customers who pay for international calling but never use it are almost certain to leave.

### 7. Churn by Payment Method

| Payment Method | Customers | Churned |
|----------------|-----------|---------|
| Direct Debit | 844 | 371 |
| Credit Card | 336 | 83 |
| Paper Check | 47 | 15 |

### 8. Geographic Highlights

| State | Churn Rate |
|-------|------------|
| CA | 61.7% (no intl plan) / 75.0% (intl plan active) |
| IN | 66.7% (intl plan, not calling) |
| KY | 50.0% (intl plan, not calling) |
| OH | 34.5% overall |
| PA | 33.3% overall |
| MD | 33.3% overall |

California is a consistent outlier across both Excel and Power BI versions. Something specific is driving churn there.

---

## Calculated Columns & Key Formulas

The workbook uses the following calculated fields:

```
Churned              =IF([Churn Label]="Yes",1,0)
Demographics         =IF([Under 30]="Yes","Under 30",IF([Senior]="Yes","Senior","Other"))
Grouped Consumption  =IF([Avg Monthly GB Download]<5,"Less than 5 GB",
                       IF([Avg Monthly GB Download]<10,"Between 5 and 10 GB","10 or more GB"))
Churn Rate %         =GETPIVOTDATA("Churned Customers",$A$2)/GETPIVOTDATA("Total Customers",$A$2)
```

PivotTables are built across all major dimensions: churn reason, category, demographics, contract type, data plan, international plan, state, and account tenure.

---

## Key Findings

1. **Month‑to‑month contracts** are the biggest structural risk (74% churn). Even loyal customers on these plans leave at ~44% after five years.
2. **Competitor pressure** drives nearly half of all explained churn, mainly via better offers and better devices.
3. **International plan mismatch** produces the highest single‑segment churn rate (71.2%) – customers pay for a feature they don't use.
4. **Unlimited plans** are over‑sold to low‑usage customers, causing a 34.7% churn rate in the sub‑5 GB tier.
5. **Senior customers** (65+) churn at 38.2%, climbing to 43.8% for the 79–88 age band.
6. **California** consistently underperforms – worth a dedicated regional investigation.

---

## Next Steps (Recommended Actions)

Based on the analysis, the following interventions would likely have the highest impact:

- **Convert month‑to‑month customers** to annual or two‑year contracts with incentives (e.g., discounted device upgrades or free months).
- **Re‑segment international plan** – automatically offer it only to customers who make international calls, or switch non‑users to a cheaper domestic plan.
- **Right‑size unlimited data plans** – move low‑usage customers (under 5 GB) to a capped plan with a lower price, while promoting the value of unlimited for heavy users.
- **Target senior retention** with dedicated support and simplified plan options.
- **Investigate California** with local market research – check for regional competitors, network issues, or pricing mismatches.

---

## Files

```
.
├── .gitignore
├── certificate.pdf
├── Churn analysis (DataBel).xlsx
├── README.md
└── assets/
    └── screenshots/
        ├── Aggregate.png
        ├── Churn-Analysis.png
        ├── Customer-Pivots.png
        ├── Customers.png
        ├── Dashboard.png
        └── Over-View.png
```

Screenshots of each sheet are in `assets/screenshots/` for quick reference.

---

## How to Open

1. Open `Churn analysis (DataBel).xlsx` in Microsoft Excel (2016 or later).
2. If PivotTables show stale data, right‑click any PivotTable → **Refresh All**.
3. Start with the `Dashboard` sheet, then drill into `Churn Analysis` and `Customer Pivots` for the underlying breakdowns.

---

## Course

This project was built as part of the [Case Study: Analyzing Customer Churn in Excel](https://www.datacamp.com/courses/case-study-analyzing-customer-churn-in-excel) on DataCamp.