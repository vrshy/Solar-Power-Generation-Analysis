# Solar Power Generation Analysis

Performance analysis of two solar plants (44 inverters): which inverters underperform, why, and what the losses cost.

**Tools:** Python (pandas, NumPy), SQL (SQLite), Power BI (DAX), Excel (VBA)

## Dashboard

![Solar Overview](screenshots/dashboard_page1.png)
![Inverter Analysis](screenshots/dashboard_page2.png)
![Excel VBA Report](screenshots/excel_report.png)

## Business problem

A plant operator needs to know which inverters are losing energy, whether the cause is downtime or low yield, and how much revenue is at stake, so maintenance can be prioritised.

## Data

Kaggle "Solar Power Generation Data": two plants, 22 inverters each, readings every 15 minutes from 15 May 2020 to 17 June 2020 (34 days).

| File | Content |
|---|---|
| `Plant_X_Generation_Data.csv` | DC power and AC power per inverter |
| `Plant_X_Weather_Sensor_Data.csv` | Irradiation, ambient temperature, module temperature |

## Data flow

```mermaid
flowchart LR
    A[Inverters and weather sensors] --> B[Data logger / SCADA<br/>15-minute CSV export]
    B --> C[Python KPI engine<br/>solar_kpis.py]
    C --> D[Daily KPI tables<br/>per inverter and per plant]
    D --> E[SQL queries<br/>solar_queries.sql]
    D --> F[Root-cause analysis<br/>rca_daily.py]
    D --> G[Power BI dashboard]
    E --> H[Findings and report]
    F --> H
    G --> H
```

## Method

1. **Clean:** parse timestamps (the generation file is day-first, the weather file is ISO), and correct the known quirk where DC power is about 10x too large.
2. **Daylight only:** an interval counts as daylight when irradiation is above 0.05 kW/m2.
3. **Downtime:** every inverter is expected to produce in every daylight interval. A missing row or zero AC power counts as not producing.
4. **KPIs per inverter per day:**
   - Availability = share of daylight intervals producing.
   - Performance ratio (PR) = final yield / reference yield.
   - Inverter efficiency = AC power / DC power while producing.
   - Energy loss = shortfall against the median inverter at the same time (peer benchmark).
   - Revenue loss = energy loss x tariff.
5. **PR index:** each inverter's average PR divided by its plant's median. 1.00 is the median inverter. This is used for ranking (see Assumptions).
6. **Flag and diagnose:** rule-based flags (downtime below peers, low efficiency, low yield). The daily pattern then separates outage days, gradual decline, step changes and persistently low yield.
7. **SQL analysis:** 9 queries (CTEs, window functions, `LAG()`, `RANK()`, conditional aggregation) to rank inverters by loss, count outage days, and check whether outages hit several inverters on the same days.

## Key findings

| | Plant 1 | Plant 2 |
|---|---|---|
| Energy generated | 5,263.8 MWh | 4,051.8 MWh |
| Availability | 99.7% | 83.3% |
| Energy lost vs peers | 143.6 MWh | 1,028.3 MWh |
| Revenue loss (at INR 4/kWh) | INR 5.74 lakh | INR 41.13 lakh |
| Inverters flagged | 2 of 22 | 10 of 22 |
| Outage inverter-days (availability below 90%) | 10 | 290 |

- **Combined loss is about 1,172 MWh (INR 46.9 lakh).** Plant 2 accounts for about 88% of it.
- **Plant 2 has a downtime problem across the plant.** Every inverter averages below 92% availability, and the 10 worst lose 46 to 88 MWh each.
- **Worst inverter in Plant 2** (`Quc1TzYxW2pYoWX`): 87.6 MWh lost, 79.9% availability, PR index 0.709.
- **Plant 1 is healthy.** Its two flagged inverters (`bvBOhCH3iADSZry`, `1BY6WEcLGh8j5v7`) show persistently low yield from the first day (PR index about 0.90 and 0.92), which points to shading, a string fault or a configuration issue rather than outages.
- Gradual PR decline on several Plant 2 inverters is consistent with soiling building up. These are hypotheses to inspect on site, not confirmed faults.

## Assumptions and limitations

- **Tariff** is assumed at INR 4/kWh. Change it at the top of `solar_kpis.py`.
- **Plant capacity** is not in the dataset, so it is estimated from the 99th percentile of the plant's DC power. This can push absolute PR above 100%, so inverters are ranked by PR index, and absolute PR is indicative only.
- **Expected output** is the median inverter at the same time. If many inverters are down together, the median falls and loss is understated.
- **Availability** here is the share of daylight time an inverter was producing. It is not contractual availability.
- **Likely causes** come from rules and daily patterns. They are hypotheses, not confirmed root causes.
- **34 days** of data cannot show seasonal effects.

## Repository

```
DATA/                 raw Kaggle CSVs
output/               Plant 1 KPI tables, summary and RCA findings
output_plant2/        Plant 2 KPI tables, summary and RCA findings
solar_kpis.py         KPI engine (set PLANT = 1 or 2)
rca_daily.py          root-cause daily-pattern view
run_sql.py            runs solar_queries.sql on the KPI tables
solar_queries.sql     the 9 SQL queries
solar_performance_analysis.ipynb   notebook walk-through
screenshots/          dashboard pages
Solar Power Generation Dash Board.pbix
```

## How to run

```
pip install pandas numpy
python solar_kpis.py      # set PLANT = 1 or 2 inside the file
python rca_daily.py
python run_sql.py         # run one query: python run_sql.py 5
```
### Excel report macro
`SolarKPI_Macro.bas` (Excel VBA) imports the daily KPI CSV, builds a per-inverter
summary with SUMIFS/AVERAGEIFS formulas, highlights outage days and underperforming
inverters with conditional formatting, and exports a one-page PDF report.
Import the module (Alt+F11 > File > Import File), save as .xlsm, then run RunAll (Alt+F8).

Open the `.pbix` file in Power BI Desktop to see the 2-page dashboard (Solar Overview, Inverter Analysis).
