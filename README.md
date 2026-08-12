# SPARTA Data Analytics Portfolio

Portfolio of data analysis capstone projects completed for the SPARTA
(Smarter Philippines through Data Analytics, R&D, Training, and Adoption)
program. The workbooks span marketing analytics, customer profiling,
municipal development indicators, education survey analysis, and
humanitarian activity tracking during COVID-19.

---

## Table of Contents

1. [Features](#features)
2. [Tech Stack](#tech-stack)
3. [File Structure](#file-structure)
4. [Getting Started](#getting-started)
5. [Configuration](#configuration)
6. [Known Limitations](#known-limitations)
7. [Contributing / Feedback](#contributing--feedback)
8. [Author](#author)

---

## Features

### QR Code Marketing Dashboard
Tracks 2016 QR code marketing campaign performance with actual-vs-plan
KPI monitoring and interactive filtering by ad location and landing page.

Key capabilities:
- KPI tracking for scans, impressions, scan-through rate, and conversions
- INDEX/MATCH 2D lookups across period and metric dimensions
- GETPIVOTDATA with IFERROR wrapping for robust dashboard display
- SUMPRODUCT for weighted aggregate calculations
- Interactive slicers for Ad Location and Landing Page
- Conditional formatting with data bars and icon sets

### Customer Profiling & Email Campaign Analytics
Drill-down analysis on customer demographics to profile segments most
likely to respond to email marketing campaigns.

Key capabilities:
- 7 pivot tables segmenting customers by age, lifestyle, zip code,
  family status, car preference, and sports interest
- 7 combo charts (bar + line) visualizing response patterns
- 500-row formula column extracting customer segment codes
- Palisade @RISK Monte Carlo simulation settings for risk analysis

### Municipality Development Analysis
Multi-dimensional comparison of Philippine municipalities across
talent, population, infrastructure, business environment, and digital
readiness indicators.

Key capabilities:
- 14 pivot tables covering 5 development dimensions
- VLOOKUP and INDEX/MATCH for cross-table lookups
- GETPIVOTDATA pulls for dashboard metric cards
- Municipality-level slicer for interactive filtering
- Conditional formatting (top 10 rules) for highlighting
- Combined dataset (359 rows) sourced from external data
- Text functions (SUBSTITUTE, LOWER) for data cleanup

### Online Learning Challenges Survey
Survey-based statistical analysis of difficulties faced by college
students during e-learning throughout the COVID-19 pandemic.

Key capabilities:
- Descriptive statistics (AVERAGE, MEDIAN, STDEV, VAR, COUNTBLANK)
- COUNTIF frequency distributions across Likert-scale responses
- SWITCH function for Likert-scale verbal interpretation mapping
- Data validation dropdowns for survey entries
- 17 conditional formatting rules (data bars, icon sets, color scales)
- Slicers for Course/Program and Year Level
- Bar charts comparing responses by year level and course

### Humanitarian Activities COVID-19 Dashboard
Tracking system for humanitarian and development activities across
Philippine regions during the COVID-19 response, using the 3W
(Who does What Where) framework.

Key capabilities:
- 795-row activity log (Table4) with 20 data columns
- 8 pivot tables breaking activities down by cluster, region,
  municipality, organization type, status, and communication channel
- 10 charts (8 bar + 2 doughnut) across Charts and Dashboard sheets
- 8 interactive slicers (Region, Province, Municipality, Status, etc.)
- 11 data validation rules including INDIRECT-based cascading dropdowns
- VLOOKUP with approximate and exact match for geographic lookups
- SUMIF and COUNTA for aggregate summaries

---

## Tech Stack

All workbooks are standard `.xlsx` format. No VBA macros or Power Query
connections are used.

| Technology | Usage |
|---|---|
| Microsoft Excel | Primary platform (Office 2019+ / Microsoft 365 recommended) |
| INDEX/MATCH | 55 instances -- 2D lookups across workbooks |
| VLOOKUP | 37 instances -- exact and approximate match lookups |
| GETPIVOTDATA | Used in 2 workbooks -- dynamic pivot value retrieval |
| Pivot Tables | 33 total across all workbooks |
| Pivot Charts | 30 total (18 bar, 6 combo bar+line, 3 line, 2 doughnut) |
| Excel Tables | 8 tables with structured references |
| Slicers | 16+ interactive filter controls |
| Conditional Formatting | 24 rules (data bars, icon sets, color scales, top 10) |
| Data Validation | 18 rules (dropdown lists, cascading INDIRECT dropdowns) |
| Descriptive Statistics | AVERAGE, MEDIAN, STDEV, VAR, COUNTBLANK, COUNTA |
| Aggregate Functions | COUNTIF, SUMIF, SUMPRODUCT |
| Logical Functions | IF, IFERROR, SWITCH, OR |
| Text Functions | LEFT, SUBSTITUTE, LOWER |
| Structured References | Table column references (e.g., `Table2[# of Scans]`) |
| Palisade @RISK | Third-party Monte Carlo simulation add-in (1 workbook) |

---

## File Structure

```
SPARTA PROJECT/
|
+-- README.md
|
+-- QR_Code_Marketing/
|   +-- Dashboard - (Lorenzo, CJ).xlsx
|
+-- Customer_Profiling_Email_Campaign/
|   +-- Drill-Down Analytics - LorenzoCJ.xlsx
|
+-- Municipality_Development_Analysis/
|   +-- SPCapstone003_CJ, Lorenzo.xlsx
|
+-- Online_Learning_Challenges_Survey/
|   +-- lorenzo_ceed_jennelle_SP201B01_capstone.xlsx
|
+-- Humanitarian_Activities_COVID19_Dashboard/
|   +-- Lorenzo, CJ (Concept Paper).pdf
|   +-- Lorenzo,CJ [Dashboard].xlsx
|
+-- Certificates/
    +-- Data Analyst Pathway.pdf
    +-- Data Associate Pathway.pdf
```

---

## Getting Started

1. Clone or download this repository.
2. Open any `.xlsx` file in Microsoft Excel (2019 or Microsoft 365
   recommended).
3. The workbooks do not use macros or external data connections that
   require enabling -- all data is self-contained.

For the Customer Profiling workbook (`Drill-Down Analytics`):
- The named ranges indicate it was built with Palisade @RISK. Full
  simulation functionality requires that add-in installed.

---

## Configuration

No configuration is required. The files are self-contained and do not
depend on external data sources, macros, or Power Query connections.

Slicers, pivot tables, and conditional formatting are all preserved
in-file and will render on any modern version of Excel.

---

## Known Limitations

- Charts and conditional formatting may not render correctly in Google
  Sheets or LibreOffice Calc. Microsoft Excel is recommended for full
  fidelity.
- The `Drill-Down Analytics` workbook uses Palisade @RISK named ranges
  internally. Simulation features require the @RISK add-in.
- The `SPCapstone003` workbook references an external source file
  (`DataSetJordanAutoRecovered.xlsx`). The pivot tables will still
  display cached data but cannot be refreshed without the source.
- The `Combined Dataset` sheet in `SPCapstone003` contains 359 rows of
  hardcoded data that was manually populated.

---

## Contributing / Feedback

This is a portfolio repository. For questions, feedback, or
collaboration inquiries, reach out through the contact below.

---

## Author

**Ceed Jennelle Lorenzo**
Email: ceedjennelle.lorenzo@gmail.com
