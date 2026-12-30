# Data Center Infrastructure Deployment & Capacity Planning Dashboard

> **SIMULATED PORTFOLIO PROJECT.** Every schedule, cost, supplier, location, risk, incident, and capacity figure in this folder is invented for learning. The hypothetical AZ-01 and AZ-02 sites are in India. No real Amazon infrastructure or confidential operational data is used.

This beginner-friendly exercise follows a six-month, two-zone infrastructure deployment from requirements through customer handover. It combines a formula-driven Excel management workbook, labelled CSV source data, and an implementation guide for a seven-page Power BI report.

## Contents and status

| Deliverable | File or folder | Status |
|---|---|---|
| Excel management workbook | [`Data_Center_Infrastructure_Management.xlsx`](Data_Center_Infrastructure_Management.xlsx) | Built and verified in Microsoft Excel; 13 requested management sheets, 10 native Excel tables, 3 PivotTables, 3 native slicers, formulas, dropdowns, conditional formatting and charts |
| Synthetic data | [`data/`](data/) | 14 model-ready UTF-8 CSV datasets plus a dataset manifest. Every CSV row is labelled as simulated. |
| Excel screenshots | [`screenshots/`](screenshots/) | Genuine desktop captures of the completed Project Overview, interactive Executive Dashboard and Gantt workbook tabs |
| Reproducible build | [`scripts/build_project.ps1`](scripts/build_project.ps1) | Runs the deterministic data/workbook generator and native Excel enhancement |
| Excel and CSV generator | [`scripts/generate_project.py`](scripts/generate_project.py) | Rebuilds the inputs, 13 requested worksheets, Gantt, Excel KPI dashboard, model diagram and Power BI assets |
| Power BI measures | [`powerbi/measures.dax`](powerbi/measures.dax) | Implementable measures with safe division, defined cut-off and stated units |
| Power BI setup | [`powerbi/POWER_BI_BUILD_GUIDE.md`](powerbi/POWER_BI_BUILD_GUIDE.md) | Import, Power Query, model, relationships, visuals and verification steps |
| Data model | [`docs/data_model.svg`](docs/data_model.svg), [`powerbi/DATA_MODEL_RELATIONSHIPS.md`](powerbi/DATA_MODEL_RELATIONSHIPS.md) | Relationship diagram and one-to-many relationship explanations |
| Readable data dictionary | [`docs/DATA_DICTIONARY.md`](docs/DATA_DICTIONARY.md) | Files, grain, key fields and business rules |
| Project demonstration | [`docs/DEMONSTRATION_SCRIPT.md`](docs/DEMONSTRATION_SCRIPT.md) | A short, truthful interview walkthrough |
| Interview preparation | [`docs/INTERVIEW_QUESTIONS_AND_ANSWERS.md`](docs/INTERVIEW_QUESTIONS_AND_ANSWERS.md) | 20 entry-level project questions and answer prompts |
| Executive status report | [`docs/EXECUTIVE_STATUS_REPORT.md`](docs/EXECUTIVE_STATUS_REPORT.md) | Verified synthetic reporting-date snapshot |
| Resume bullets | [`RESUME_BULLETS.md`](RESUME_BULLETS.md) | Three ATS-friendly bullets based on the completed simulation |

**Power BI Desktop is not installed in the generation environment.** Therefore, there is deliberately no `.pbix` file. Build and save a genuine PBIX locally by following the included Power BI guide. Do not describe the manual design as a completed published Power BI dashboard.

## Problem, purpose, and learning objectives

Data-center program teams need one dependable view of dates, cost, delivery, staffing, risk, technical readiness, and handover. Separate spreadsheets make it difficult to spot a late long-lead purchase, compare a forecast with the baseline, or distinguish an installed rack from one that is safe to use.

The project demonstrates how an entry-level technical infrastructure program manager can:

- maintain an auditable schedule and milestone baseline;
- plan costs, actual spend, commitments, resource demand and procurement;
- score and explain delivery risks and issues;
- calculate usable IT capacity from power, cooling and commissioning evidence;
- summarize the status at one fixed reporting date; and
- build a small Excel-to-Power-BI reporting workflow without relying on any real-company data.

## Scenario and fixed assumptions

| Assumption | Simulated value |
|---|---|
| Duration | 1 January–30 June 2027 (six months) |
| Reporting cut-off | 31 March 2027 |
| Facilities | Hypothetical AZ-01 and AZ-02, India |
| Rack target | 200 total: 100 per zone |
| IT load | 6 kW per rack; 600 kW per zone; 1,200 kW (1.2 MW) total |
| Budget | ₹40 crore (INR 400,000,000) |
| Lifecycle | Seven phases; 9 tasks per phase; 63 uniquely identified tasks |
| Currency | INR; crore is only a display unit in executive summaries |

All dates are scenario dates; they do not change based on the machine's current date. Future monthly actual spend is blank/zero at the March 31 snapshot, not a forecast of expenses already paid.

## Folder guide

```text
.
|-- Data_Center_Infrastructure_Management.xlsx
|-- README.md
|-- RESUME_BULLETS.md
|-- requirements.txt
|-- data/
|   |-- dataset_manifest.csv
|   |-- project_schedule.csv
|   |-- budget_tracker.csv
|   `-- ...11 other labelled source/dimension CSV files
|-- docs/
|   |-- data_model.svg
|   |-- DATA_DICTIONARY.md
|   |-- DEMONSTRATION_SCRIPT.md
|   |-- EXECUTIVE_STATUS_REPORT.md
|   `-- INTERVIEW_QUESTIONS_AND_ANSWERS.md
|-- powerbi/
|   |-- measures.dax
|   |-- DATA_MODEL_RELATIONSHIPS.md
|   `-- POWER_BI_BUILD_GUIDE.md
|-- screenshots/
|   |-- 01-project-overview.png
|   |-- 02-executive-dashboard.png
|   `-- 03-gantt-chart.png
`-- scripts/
    |-- build_project.ps1
    |-- generate_project.py
    |-- validate_project.py
    `-- add_excel_pivots.ps1
```

## Technology and architecture

- **Python 3.11 + openpyxl:** create reproducible, explicitly simulated CSV data, workbook layout, formulas, data validation, conditional formatting and Excel charts.
- **Microsoft Excel for Windows:** convert the source ranges into native Excel tables; create real PivotTables and slicers; calculate and cache formulas. The workbook is saved as an ordinary editable `.xlsx`.
- **Power Query:** import the versioned CSV files (or Excel tables), set explicit types and refresh transformations.
- **Power BI Desktop + DAX:** build the manually guided star-schema model, reporting measures, pages, slicers and visuals locally. The installed Power BI application is a prerequisite, not a delivered PBIX.

The report cut-off is fixed at March 31, 2027. CSVs are the traceable import layer; the Excel workbook contains formulas for spreadsheet users; DAX repeats clearly defined measures for the optional Power BI model. Project schedule, budget, procurement, capacity, milestones, risk, issue, resource and testing facts are kept separate to avoid joining and double-counting unrelated row grains.

## Data dictionary and the lifecycle

Full column-level detail is in [`docs/DATA_DICTIONARY.md`](docs/DATA_DICTIONARY.md); [`data/dataset_manifest.csv`](data/dataset_manifest.csv) lists each source file, its row grain, key, reporting date and simulated-data classification.

| Phase | Example schedule work | Primary collaborating teams |
|---|---|---|
| 1. Requirements and capacity planning | Rack/power assumptions, need-by dates, baseline approval | Planning, Operations, Finance |
| 2. Infrastructure design | Electrical single-line diagrams, cooling, network and control design | Electrical Engineering, Mechanical Engineering, Fiber and Network, Controls, Quality Assurance |
| 3. Procurement | Purchase orders, supplier quality and delivery follow-up | Procurement, Supply Chain, Finance |
| 4. Construction and installation | Work permits, containment, rack and cooling installation | Construction, Electrical Engineering, Mechanical Engineering, Quality Assurance |
| 5. Electrical and network integration | Power distribution, UPS energization, fiber, switching, alarms | Electrical Engineering, Fiber and Network, Controls |
| 6. Testing and commissioning | Witnessed system tests, issue rework, readiness certification | Commissioning, Quality Assurance, Electrical Engineering, Mechanical Engineering, Fiber and Network |
| 7. Customer handover | Training, evidence packs, asset acceptance and sign-off | Operations, Commissioning, Planning |

The 12 named teams are Planning, Finance, Procurement, Construction, Electrical Engineering, Mechanical Engineering, Controls, Fiber and Network, Commissioning, Operations, Supply Chain and Quality Assurance.

## Business rules and KPI definitions

| Measure | Definition |
|---|---|
| Overall completion | Average task completion fraction; each unique task contributes once. |
| Schedule variance, days | Actual completion minus planned end for a completed task; otherwise forecast completion minus planned end. Positive days are late; negative days are early. |
| Delayed task status | Snapshot label for an incomplete task forecast late. The Power BI `Delayed Tasks` measure also catches completed-late tasks from their positive date variance. |
| Budget remaining | Planned budget minus actual spend minus outstanding commitments for that department-month. |
| Forecast final cost | Reported-period actual spend plus a 108% plan-based estimate for unreported future months. This is a deliberately simple simulated estimate, not a contract or financial forecast. |
| Budget variance | Planned budget minus forecast final cost. Positive is favourable; negative means forecast overspend. |
| Budget utilization | Actual expenditure through the reporting date divided by total planned budget. |
| Risk score | Probability (1–5) × impact (1–5). Severity is Critical (16–25), High (10–15), Medium (5–9), or Low (1–4). Resolved risks remain in the register but do not count as open high/critical risks. |
| Delivery delay | Full deliveries use actual minus expected delivery, floored at zero. Incomplete past-due orders use the reporting date minus expected date; future due dates have zero current delay. |
| Resource utilization | Actual allocated FTE divided by available capacity FTE. More than 100% flags an over-allocation. Resource shortage is planned FTE minus available FTE, floored at zero. |
| Usable rack capacity | Minimum of commissioned racks, whole rack-equivalents supported by available power, and whole rack-equivalents supported by available cooling. Installed count alone never grants usable capacity. |
| Capacity utilization | Operational racks divided by rack-ready usable capacity; safe-divide returns zero when usable capacity is zero. |
| Procurement performance | Fully delivered POs delivered by their expected dates divided by all distinct POs. |
| Testing completion | Average test-completion fraction, with passed/failed = 100%, in-progress = 50%, not-started/blocked = 0%. |
| Testing pass rate | Passed tests divided by passed plus failed tests. Unexecuted tests are not counted as passed. |
| Handover readiness | Weighted readiness indicator: 50% testing completion + 30% commissioned racks / planned racks + 20% completed milestones / total milestones. It is not a formal acceptance decision. |

These are teaching definitions chosen for the simulation. Ask the business owner before reusing them for a real construction, commissioning or finance process.

## Excel workbook: sheets and use

The 13 named tabs supplied in the request are present. Excel adds one supporting **Pivot Tables** sheet and a hidden **Lookup Lists** sheet; those are implementation support, not extra model facts.

1. **Project Overview** — scenario, baseline assumptions, KPI cards and visible data-integrity checks.
2. **Master Project Schedule** — 63 activities, zones, seven phases, owners, planned/actual/forecast dates, dependencies, percent complete, priority, formula-driven variance and snapshot status.
3. **Gantt Chart** — 26 weekly periods, with formula-linked planned/actual bars for up to 100 schedule rows; late rows highlighted.
4. **Budget Tracker** — 72 department-month records; planned, actual, committed, remaining, forecast, variance and utilization formulas.
5. **Resource Tracker** — 12 team allocations, actual FTE, availability, utilization and formula-driven shortage.
6. **Risk Register** — 22 simulated risks with probability × impact, formula-driven severity, owner, mitigation and current status.
7. **Procurement Tracker** — 21 sample POs with delivered quantities, due/actual dates, calculated delay, cost and delivery status.
8. **Capacity Planning** — one snapshot per zone; actual racks, power, cooling, needs and formula-derived rack-ready capacity.
9. **Milestone Tracker** — 14 zone milestones with baseline/forecast/actual dates and date variance.
10. **Issue and Escalation Log** — 14 sample technical or delivery issues with priority, owner, action and due date.
11. **Testing and Commissioning** — 16 zone-specific acceptance/readiness checks with results and completion formulas.
12. **Correction of Errors (COE)** — six training examples connecting cause, impact, correction, prevention and lesson.
13. **Executive Dashboard** — KPI cards, formula-driven summary charts, and AZ/department dropdown filters. Native Excel PivotTables and three clickable slicers filter the companion pivot summaries.

Table headings are filterable; update the simulated records and select **Data > Refresh All** to refresh pivots. Do not type into formula cells unless you intend to replace the calculation. Weekly gantt fills use a one-week resolution; date-level analysis belongs in the schedule table.

## Screenshots

These are actual captures of the Windows Excel workbook, not fabricated mockups. **All shown project content is fictional and simulated.** Power BI is described in the included build guide; these screenshots do not represent an exported or published Power BI report.

### Project overview

![Excel Project Overview with fixed project assumptions and reporting-date KPIs](screenshots/01-project-overview.png)

### Interactive executive dashboard

![Excel executive dashboard with PivotTables, slicers, and charts](screenshots/02-executive-dashboard.png)

### Weekly delivery Gantt

![Excel weekly Gantt with schedule status, actual progress and project dates](screenshots/03-gantt-chart.png)

## Power BI pages and model

The planned seven pages are **Executive Overview**, **Schedule Management**, **Financial Management**, **Capacity Planning**, **Risk and Issue Management**, **Procurement and Resources**, and **Commissioning and Handover**. The build guide describes cards, tables, a risk matrix, a Gantt/matrix option, drill-through, sensible slicers and a clean navy/white/grey/green/amber/red theme.

Use the supplied [`docs/data_model.svg`](docs/data_model.svg) and [`powerbi/DATA_MODEL_RELATIONSHIPS.md`](powerbi/DATA_MODEL_RELATIONSHIPS.md) to create one-to-many, single-direction links from Date, Availability Zone and Department dimensions into their applicable fact tables. Do not relate fact tables directly. The reporting date is a known constant, not `TODAY()`. Detailed import steps and all DAX are provided in [`powerbi/POWER_BI_BUILD_GUIDE.md`](powerbi/POWER_BI_BUILD_GUIDE.md) and [`powerbi/measures.dax`](powerbi/measures.dax).

Budget has department/month grain and no AZ split, so an AZ slicer must not be expected to change its total. Each fact has only one active date role; build role-playing date dimensions if a report must filter two date columns at once.

## Install and rebuild on Windows

### Prerequisites

1. Windows 10/11, Microsoft Excel desktop, Python 3.11, and PowerShell.
2. For the Power BI report only, install Microsoft Power BI Desktop locally.

### Build all available deliverables

From this project folder, open PowerShell and run:

```powershell
py -3.11 -m pip install -r requirements.txt
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\build_project.ps1
```

The build deterministically rewrites the synthetic datasets/workbook/Power BI guide files, then uses local Excel automation to add genuine Excel tables, PivotTables, slicers and recalculated/cached cell values. It does not contact a supplier or external infrastructure system. Do not run the generator over user-edited synthetic data that you want to keep: regenerating resets the example to its deterministic baseline.

If you only want to regenerate CSVs and workbook layout without Excel automation, run `py -3.11 .\scripts\generate_project.py`. The PowerShell enhancement is required for native Excel PivotTables/slicers and pre-calculated formula values.

## Refresh in Excel / import in Power BI

- Open the `.xlsx` using **Excel desktop**. Recalculation is set to automatic. Edit an input cell, review the related formula and choose **Data > Refresh All** to update the PivotTables.
- In Power BI Desktop, load the 14 source tables listed in `powerbi/POWER_BI_BUILD_GUIDE.md`. `dataset_manifest.csv` documents the source and is not a model fact. Each source table has an explicit `Data Classification` label column; keep it for provenance or remove it consistently in Power Query.
- Set dates with the stated locale, amounts to numeric INR, counts to whole numbers and percentage decimals to Percentage format. `0.25` means 25%.
- Create the documented one-to-many relationships, paste the DAX measures, create report pages, and validate before presenting. Save a real PBIX on the machine that has Power BI Desktop.

## Testing and validation

The deterministic generator runs source-level checks before writing the workbook:

- the budget allocation reconciles exactly to INR 400,000,000;
- the schedule has 63 unique IDs and every semicolon-separated dependency exists;
- planned task dates and known actual start/completion dates are chronological;
- risk probability/impact values are in the 1–5 range;
- planned resource demand exceeds available capacity by 5 FTE across three teams;
- planned capacity is 100 racks per zone and 1,200 kW total;
- operational racks do not exceed commissioning; commissioned racks do not exceed installed racks; rack-ready capacity is bounded by power and cooling;
- data/model CSVs are explicitly marked simulated and include a manifest.

The full Windows Excel build additionally confirms 63 schedule rows, 22 risk rows, 10 native data tables, 3 native PivotTables and 3 slicer caches. It calculates and caches formula values before saving. Project Overview contains in-workbook budget, ID and capacity checks.

For the Power BI model, reconcile at the **same** March 31 cut-off: ₹40 crore planned, ₹20.88 crore actual, ₹42.48 crore forecast, 63 task IDs, 22 risks, 14 milestones, and 17 operational racks. Budget may not split by zone, and unexecuted tests may not be counted as passed.

## Verified sample findings (simulated)

At the fixed reporting date, Excel calculates **54.1% average task completion**, **₹20.88 crore actual expenditure**, and a **₹42.48 crore forecast**. The forecast is ₹2.48 crore above the ₹40 crore plan (negative favourable variance). It reports 8 currently delayed/incomplete task statuses and 12 open high/critical risks. Each zone has an eventual 100-rack plan, but only 17 racks are operational now; usable capacity is 23 racks because power, cooling and commissioning readiness cap the current supply. The procurement tracker contains partial or late delivery examples and the test log includes both failed and passed simulated checks. See the exact cut-off table and caveats in [`docs/EXECUTIVE_STATUS_REPORT.md`](docs/EXECUTIVE_STATUS_REPORT.md).

## Limitations and future improvements

- **No PBIX:** Power BI Desktop is not installed here; no fake report file is supplied.
- This is a small, deterministic, fictional snapshot, not a live project-management or telemetry system.
- The 108% future-month forecast is a transparent classroom assumption, not a validated earned-value/cost-to-complete model.
- CSV and Excel data can be edited manually; production use would need permissions, controlled baselines, audit trails and backups.
- The Excel Gantt uses weekly periods; more detailed schedule tools may be needed for a large critical-path programme.
- A single active relationship date per fact simplifies the model. Use role-playing date dimensions if simultaneous planned/actual date slicing is required.
- Risk and issue examples, named suppliers, personal-style owner initials, and capacity numbers are invented. They do not describe actual people, vendors, locations or facilities.

Practical next steps include scenario toggles, critical-path logic, earned-value measures, evidence approval workflows, supplier lead-time distributions, outage/failure simulation, forecast confidence intervals, and Power BI row-level access controls after the business requirements are defined.

## Interview/demo materials

Use [`docs/DEMONSTRATION_SCRIPT.md`](docs/DEMONSTRATION_SCRIPT.md) for the walkthrough, [`docs/INTERVIEW_QUESTIONS_AND_ANSWERS.md`](docs/INTERVIEW_QUESTIONS_AND_ANSWERS.md) to prepare explanations, and [`RESUME_BULLETS.md`](RESUME_BULLETS.md) for truthful ATS-friendly statements. Present this only as a personally built simulation; do not claim a customer deployment, operational result, cost saving, or Amazon project.
