# Analyzing Customer Churn — Excel Case Study

Same dataset as the Power BI version, but rebuilt entirely in Excel — PivotTables, calculated columns, and a full dashboard. If anything, this version forced cleaner thinking: without Power BI's drag-and-drop visuals, every number had to be deliberately constructed.

The dataset: 6,687 customers from Databel, a fictitious telecom. The problem: a **26.86% churn rate**. The job: figure out where it's coming from and what to do about it.

Built as part of the [Analyzing Customer Churn in Excel](https://www.datacamp.com/courses/case-study-analyzing-customer-churn-in-excel) case study on DataCamp.

---

## Workbook Structure

Six sheets, each serving a specific purpose:

| Sheet | Purpose |
|---|---|
| `Customers` | Raw data — 6,687 rows, 30 columns |
| `Aggregate` | Grouped/aggregated layer for PivotTable feeding |
| `Customer Pivots` | Churn reason and category breakdowns |
| `Churn Analysis` | Cross-tab analysis by age, contract, data plan, and geography |
| `Over View` | Summary KPIs and state-level churn table |
| `Dashboard` | Final visual dashboard |

---

## Key Metrics

| Metric | Value |
|---|---|
| Total Customers | 6,687 |
| Churned Customers | 1,796 |
| Churn Rate | **26.86%** |
| Avg Monthly Charge | $31.04 |
| Avg Account Length | 32.4 months |
| Avg Monthly GB Download | 6.68 GB |
| Avg Customer Service Calls | 0.91 |

---

## Analysis Breakdown

### Churn by Reason

Top churn reasons (% of all churned customers):

| Reason | Share |
|---|---|
| Competitor made better offer | **16.87%** |
| Competitor had better devices | **16.54%** |
| Attitude of support person | 11.30% |
| Don't know | 6.85% |
| Competitor offered more data | 6.12% |
| Competitor offered higher download speeds | 5.29% |
| Price too high | 4.12% |
| Product dissatisfaction | 4.06% |
| Network reliability | 3.84% |

Within the Competitor category specifically:
- Better offer: 37.6%
- Better devices: 36.9%
- More data: 13.7%
- Higher download speeds: 11.8%

### Churn by Category

| Category | Churned Customers |
|---|---|
| Competitor | 207 |
| Attitude | 84 |
| Dissatisfaction | 70 |
| Price | 56 |
| Other | 47 |

Competitor pressure accounts for **nearly half** of all categorized churn.

### Churn by Age Group

| Age Group | Churn Rate |
|---|---|
| Under 30 | 23.0% |
| Other (30–64) | 24.7% |
| Senior (65+) | **38.2%** |

And broken down by age band:

| Age Band | Customers | Churn Rate |
|---|---|---|
| 19–28 | 1,093 | 22.0% |
| 29–38 | 1,234 | 24.2% |
| 39–48 | 1,318 | 25.0% |
| 49–58 | 1,123 | 25.0% |
| 59–68 | 1,074 | 27.9% |
| 69–78 | 603 | **39.8%** |
| 79–88 | 242 | **43.8%** |

Churn climbs consistently with age. The 79–88 band is losing nearly half its customers.

### Churn by Contract Type

| Contract | Customers | Churned | Churn Rate |
|---|---|---|---|
| Month-to-Month | 571 | 423 | **74.1%** |
| One Year | 285 | 34 | 11.9% |
| Two Year | 371 | 12 | **3.2%** |

The month-to-month contract is the most structurally dangerous segment in the entire dataset. Customers on two-year contracts churn at 3.2% — more than 20x lower than month-to-month.

Churn by contract tenure also tells a story:

| Account Length | Month-to-Month Churn |
|---|---|
| 1–12 months | **81.7%** |
| 13–24 months | 72.6% |
| 25–36 months | 71.8% |
| 37–48 months | 73.9% |
| 49–60 months | 47.4% |
| 61–72 months | 43.5% |

Even long-tenured month-to-month customers are churning at nearly 44%.

### Churn by Data Plan & Consumption

| Unlimited Plan | Churn Rate |
|---|---|
| No | **16.1%** |
| Yes | **32.1%** |

Broken down by actual usage:

| Consumption | No Unlimited Plan | With Unlimited Plan |
|---|---|---|
| Less than 5 GB | 12.3% | **34.7%** |
| Between 5–10 GB | 31.9% | 33.6% |
| 10 GB or more | 27.5% | 27.7% |

Low-usage customers on unlimited plans churn at 34.7% — they're overpaying for data they don't use and they know it.

### Churn by International Plan

| Intl Plan | Not Calling Internationally | Calling Internationally |
|---|---|---|
| No | 20.0% | 40.3% |
| Yes | **71.2%** | **7.6%** |

The 71.2% figure is the most striking number in the dataset. Customers paying for an international plan but not making international calls churn at an extraordinary rate — they're locked into a plan that doesn't match their behavior, and they leave.

### Churn by Payment Method

| Payment Method | Customers | Churned |
|---|---|---|
| Direct Debit | 844 | 371 |
| Credit Card | 336 | 83 |
| Paper Check | 47 | 15 |

### Geographic Highlights

Highest churn rate states (non-trivial sample sizes):

| State | Churn Rate |
|---|---|
| CA | **61.7%** (no intl plan) / 75.0% (intl plan active) |
| IN | 66.7% (intl plan, not calling) |
| KY | 50.0% (intl plan, not calling) |
| OH | 34.5% overall |
| PA | 33.3% overall |
| MD | 33.3% overall |

California remains the most extreme outlier — consistent with the Power BI analysis.

---

## Calculated Columns & Formulas

Key fields built in the workbook:

```
Churned              =IF([Churn Label]="Yes",1,0)
Demographics         =IF([Under 30]="Yes","Under 30",IF([Senior]="Yes","Senior","Other"))
Grouped Consumption  =IF([Avg Monthly GB Download]<5,"Less than 5 GB",
                       IF([Avg Monthly GB Download]<10,"Between 5 and 10 GB","10 or more GB"))
Churn Rate %         =GETPIVOTDATA("Churned Customers",$A$2)/GETPIVOTDATA("Total Customers",$A$2)
```

PivotTables built across: churn reason, churn category, demographics, contract type, data plan, international plan, state, and account tenure.

---

## Key Findings

- **Month-to-month contracts** are the biggest structural problem — 74% churn rate, and even long-tenure customers on these contracts churn at ~44%
- **Competitor pressure** drives nearly half of all explained churn — primarily better offers and better devices
- **International plan mismatch** produces the single highest churn rate in the data: 71.2% for customers paying for intl calling but not using it
- **Unlimited plan overselling** to low-usage customers creates a 34.7% churn rate in the sub-5 GB tier
- **Senior customers** (65+) churn at 38.2% — rising steadily to 43.8% in the 79–88 band
- **California** is a consistent outlier across both this and the Power BI version — something specific is happening there

---

## Files

```
├── Churn_analysis_DataBel.xlsx
├── README.md
├── certificate/
│   └── customer_churn_excel_certificate.pdf
├── datasets/
│   └── (first sheet in the workbook excel file)
└── screenshots/
    ├── overview_sheet.png
    ├── dashboard.png
    ├── churn_analysis_pivots.png
    └── customer_pivots.png
```

---

## How to Open

1. Open `Churn_analysis_DataBel.xlsx` in Microsoft Excel (2016 or later recommended)
2. If PivotTables show stale data, right-click any PivotTable → Refresh All
3. Start with the `Dashboard` sheet, then drill into `Churn Analysis` and `Customer Pivots` for the underlying breakdowns

---

## Course

[Case Study: Analyzing Customer Churn in Excel](https://www.datacamp.com/courses/case-study-analyzing-customer-churn-in-excel) — DataCamp