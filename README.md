# Data Center Infrastructure Deployment & Capacity Planning Dashboard

> **SIMULATED ENGINEERING PORTFOLIO PROJECT.** Every facility, date, task, supplier, cost, risk, test, owner and capacity figure is fictional. AZ-01 and AZ-02 represent hypothetical sites in India. The datasets are labelled simulated and contain no real facility data.

This project models a six-month data-center build from capacity planning through handover. A formula-driven Excel workbook and reproducible CSV sources support technical delivery tracking. Power BI Desktop is not installed in the build environment, so this repository includes executable Power Query scripts, a DAX measures library, a documented star schema and a detailed seven-page report build specification—not a fabricated PBIX.

## Project overview

| Assumption | Simulated baseline |
|---|---|
| Delivery period | January 1–June 30, 2027 |
| Reporting cut-off | March 31, 2027 |
| Availability zones | AZ-01 and AZ-02, India (hypothetical) |
| Planned racks | 200 total; 100 per zone |
| Design IT load | 6 kW per rack; 600 kW per zone; 1,200 kW (1.2 MW) total |
| Project budget | ₹40 crore (INR 400,000,000) |
| Delivery plan | 7 phases; 9 tasks per phase; 63 uniquely identified activities |
| Cross-functional teams | 12 engineering, planning, commercial, supply and operations teams |

## Problem statement and objectives

Programme teams need a consistent way to track the schedule, expenditure, staffing, equipment, risks, issues, technical readiness and customer handover. Independent trackers can make it difficult to connect a late delivery with a commissioning dependency or to distinguish installed equipment from usable capacity.

This simulation demonstrates how to:

- maintain a dated task baseline, forecast and traceable dependencies;
- reconcile planned, actual, committed and forecast expenditure;
- monitor procurement, team utilization, risks, issues and milestones;
- calculate usable rack capacity from commissioning, power and cooling;
- build a filterable Excel status report and a reproducible Power BI model; and
- validate the outputs while keeping reporting cut-off and data provenance explicit.

## Technology stack and system architecture

- **Python 3.11 and openpyxl:** deterministic synthetic datasets, workbook layout, formulas, charts, validation and reproducible build.
- **Excel desktop for Windows:** native Excel tables, PivotTables, slicers and formula recalculation.
- **Power Query M:** independent, explicitly typed CSV import queries for the fourteen model tables.
- **Power BI Desktop and DAX:** the documented local semantic model and interactive report; Desktop is required to create and render the PBIX.

```text
Synthetic CSV files (source layer)
           |                         `dataset_manifest.csv` (documentation only)
           +--> Excel tables --> formulas, Gantt, PivotTables, slicers, KPI workbook
           |
           +--> Power Query M --> date / department / availability-zone dimensions
                                      | one-to-many, single-direction relationships
                                      +--> separate schedule, budget, capacity, risk,
                                           resource, procurement, milestone, issue,
                                           commissioning and incident facts
                                            --> DAX measures --> seven Power BI pages
```

CSV source fields are stored with UTF-8 encoding and a per-row simulated-data label. Counts are whole numbers; percentages are decimals (`0.25` = `25%`); currency values are INR, not crores; dates are ISO `YYYY-MM-DD`. The fixed report cut-off is March 31, 2027—not the computer's current date.

### Repository layout

```text
.
|-- Data_Center_Infrastructure_Management.xlsx
|-- README.md
|-- requirements.txt
|-- data/                       14 model CSVs + dataset manifest
|-- docs/                       data dictionary, model diagram, status, walkthrough
|-- powerbi/
|   |-- measures.dax
|   |-- DATA_MODEL_RELATIONSHIPS.md
|   |-- POWER_BI_BUILD_GUIDE.md
|   `-- PowerQuery/             14 typed queries + CSV loader + local folder setting
|-- screenshots/                genuine screenshots of completed Excel sheets
`-- scripts/                    deterministic build, Excel automation and validation
```

## Data model

The supplied [star-schema diagram](docs/data_model.svg) and [relationship dictionary](powerbi/DATA_MODEL_RELATIONSHIPS.md) describe the keys, fact grains, active date roles and filtering rules.

| Dimension | Filters these fact tables |
|---|---|
| Date Dimension (`Date`) | Schedule by planned start; Budget by month-start; Risk and Issues by resolution target; Procurement by expected delivery; Capacity by need-by; Milestones by baseline; Commissioning by planned test; COE by incident date. |
| Availability Zone Dimension (`Availability Zone`) | Schedule, Procurement, Capacity, Milestones, Issues, and Testing/Commissioning. |
| Department Dimension (`Department`) | Schedule, Budget, Resources, Risk owner department, Issues and Testing/Commissioning. |

Each relationship is one-to-many and single-direction from dimension to fact. **Do not relate fact tables to one another.** Project Parameters is a disconnected assumptions table. The budget data has department/month grain and no AZ allocation; an AZ filter must not be presented as splitting costs by facility. The budget date key is the first of each month, so use `Date Dimension[Year-Month]` for monthly financial analysis.

## Seven-phase delivery lifecycle

| Phase | Example work |
|---|---|
| 1. Requirements and capacity planning | Rack/power assumptions, demand, need-by dates and baseline |
| 2. Infrastructure design | Electrical, cooling, rack-layout, network and control design |
| 3. Procurement | Orders, supplier quality and delivery follow-up |
| 4. Construction and installation | Permits, containment, racks, cooling and inspection |
| 5. Electrical and network integration | UPS, power distribution, fiber, switching and monitoring |
| 6. Testing and commissioning | Electrical, UPS, cooling, network, controls and safety acceptance |
| 7. Customer handover | Evidence pack, operations training, zone acceptance and lessons learned |

The 12 represented delivery functions are Planning, Finance, Procurement, Construction, Electrical Engineering, Mechanical Engineering, Controls, Fiber and Network, Commissioning, Operations, Supply Chain and Quality Assurance.

## Excel workbook features

The verified [Excel workbook](Data_Center_Infrastructure_Management.xlsx) contains all thirteen requested management sheets:

1. **Project Overview:** fixed assumptions, reporting-date KPI cards and visible integrity checks.
2. **Master Project Schedule:** 63 unique activities, owners, team, phase, AZ, dependencies, planned/actual/forecast dates, status, priority and formula-driven schedule variance.
3. **Gantt Chart:** weekly planned and actual progress over 26 weeks, with color-coded bars and space for up to 100 tasks.
4. **Budget Tracker:** 72 department/month records with planned, actual, committed, remaining, forecast, variance and utilization formulas.
5. **Resource Tracker:** 12 department allocations with FTE availability, utilization and shortages.
6. **Risk Register:** 22 risks with formula-derived score and severity.
7. **Procurement Tracker:** 21 purchase orders, actual/expected receipts, delivery status and calculated delay.
8. **Capacity Planning:** one AZ snapshot per row with installed, commissioned, operational, power, cooling and usable racks.
9. **Milestone Tracker:** 14 zone-specific baseline, forecast and actual records.
10. **Issue and Escalation Log:** 14 accountable simulated blockers and corrective actions.
11. **Testing and Commissioning:** 16 zone-specific technical and handover checks.
12. **Correction of Errors (COE):** six synthetic incident-learning examples.
13. **Executive Dashboard:** KPI cards, summary charts, AZ/department dropdown filters and three native Excel slicers for companion PivotTables.

Excel provides ten native tables, three PivotTables, dropdown validation, conditional formatting and a formula-linked Gantt. The build script recalculates and caches the formulas in Excel. Use **Data > Refresh All** after changing table inputs.

## Power BI report specification and implementation status

All seven pages are **specified but not yet built or visually verified**. Use the runnable-per-query [Power Query scripts](powerbi/PowerQuery/README.md), the [Power BI build guide](powerbi/POWER_BI_BUILD_GUIDE.md), the [relationship guide](powerbi/DATA_MODEL_RELATIONSHIPS.md) and the [DAX library](powerbi/measures.dax) to create the report locally.

| Page | Recommended visuals and fields | Primary slicers/interactions |
|---|---|---|
| **1. Executive Overview** | Completion, planned/actual cost, variance, completed/on-time milestones, delayed tasks, high-severity open risks, operational racks and forecast handover cards; zone status table. | AZ, department, reporting cut-off; select a zone to cross-filter applicable delivery visuals. |
| **2. Schedule Management** | Weekly matrix Gantt with planned/actual colored bars; phase/department progress; late-task detail with owner and positive schedule variance; upcoming milestones. | AZ, department, phase, status and week. Phase filtering applies to schedule rows, not unrelated facts. |
| **3. Financial Management** | Monthly planned vs. actual columns; department actual/forecast cost and variance; utilization and forecast cards. Distinguish zero future actuals from forecast. | Year-Month and department. No AZ breakdown is available in the source data. |
| **4. Capacity Planning** | Planned/installed/commissioned/operational rack comparison by AZ; power and cooling utilization; usable supply vs. forecast demand; need-by vs. handover dates. | AZ and date, with commissioned and usable counts visible together. |
| **5. Risk and Issue Management** | 5×5 probability/impact risk heatmap; severity distribution; overdue open-risk actions; issue priority/status by responsible team; risk and issue detail tables. | Owner department and separate risk/issue statuses. Risk records have no AZ field, so AZ filters issues only; risk KPIs remain programme-wide. |
| **6. Procurement and Resource Management** | PO ordered vs. delivered quantity; due/late/unreceived orders; due-PO on-time performance by supplier; FTE utilization and shortage by team. | AZ, department and due month. |
| **7. Commissioning and Handover** | Check pass/fail and completion; readiness by zone/system; commissioned and operational capacity; baseline-vs-forecast milestone dates; documented handover-readiness indicator. | AZ, responsible department, test status and planned test date. |

The report guide gives exact matrix field wells, conditional-formatting fields, slicer scope, default 16:9 theme, drill-through detail and cross-filter rules. It recommends a built-in Power BI Matrix for the schedule Gantt and risk heatmap; no custom visual download is required.

**PBIX and Power BI screenshots are not included.** Power BI Desktop is unavailable in this environment. A native report cannot be responsibly created, rendered, tested or captured without the application. The three committed images below are real Excel screenshots—not Power BI page previews. No mockups are presented as completed report pages. Remaining desktop steps and the screenshot capture checklist are documented in the Power BI guide.

## Dashboard screenshots

All images are genuine screenshots of the completed Windows Excel workbook. The scenario numbers and facility content shown are simulated.

### Excel Project Overview

![Excel Project Overview showing the simulated assumptions and validated reporting-date KPI cards](screenshots/01-project-overview.png)

### Excel Executive Dashboard

![Excel Executive Dashboard with PivotTables, interactive slicers and charts](screenshots/02-executive-dashboard.png)

### Excel weekly deployment Gantt

![Excel Gantt with simulated tasks and weekly color-coded planned and actual bars](screenshots/03-gantt-chart.png)

## KPI definitions and business rules

| KPI | Definition |
|---|---|
| Overall task completion | Mean completion fraction across each distinct schedule task exactly once. |
| Schedule variance (days) | Actual finish minus baseline finish if complete; otherwise forecast finish minus baseline. Positive is late. |
| Delayed tasks | Incomplete snapshot tasks forecast to finish after baseline; a late completed task remains Complete but carries positive variance. |
| Budget remaining | Planned amount − actual spend − outstanding commitment. |
| Forecast final cost | January–March actual spend plus a fixed 108%-of-plan estimate for each unreported month. It is an explicit scenario formula, not a validated estimate at completion. |
| Budget variance | Planned budget − forecast final cost. Negative indicates forecast overspend. |
| Cost utilization | Actual expenditure ÷ planned project budget. Future-month actuals are deliberately zero at the reporting cut-off. |
| Risk score/severity | Probability (1–5) × impact (1–5); Critical 16–25, High 10–15, Medium 5–9, Low 1–4. Resolved items are excluded from open risk KPIs. |
| Procurement performance | Fully delivered purchase orders on time ÷ orders due on or before March 31, 2027. Future orders are not counted in the denominator. |
| Resource utilization | Actual allocated FTE ÷ available FTE. The shortage is `max(0, planned FTE - available FTE)`. |
| Usable rack capacity | Minimum of commissioned racks, available-power rack equivalents, and available-cooling rack equivalents. Installed count alone is not capacity. |
| Capacity utilization | Operational racks ÷ usable rack-ready racks, with safe division. |
| Testing completion | Average row completion fraction: passed/failed = 100%, in-progress = 50%, not started/blocked = 0%. |
| Test pass rate | Passed checks ÷ checks that passed or failed; unexecuted checks are excluded. |
| Handover readiness | Scenario indicator: 50% test completion + 30% commissioned racks/planned racks + 20% complete milestones/all milestones. It is not a formal acceptance gate. |

## Setup and reproducible build

### Local Excel and synthetic data

Requirements: Windows, Python 3.11, PowerShell, Microsoft Excel desktop. In PowerShell, from the repository root:

```powershell
py -3.11 -m pip install -r requirements.txt
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\build_project.ps1
```

The deterministic build regenerates the labelled CSV source data and workbook, creates the Excel tables/PivotTables/slicers using local Excel automation, recalculates formulas and runs `scripts/validate_project.py`. **Regeneration resets the sample data.** Back up any changes first.

To rerun just the data/workbook-layout generator, use `py -3.11 .\scripts\generate_project.py`; Excel automation is required to add native PivotTables/slicers and to refresh cached formula values. The `.m` scripts are emitted by the same generator and can be regenerated independently from the CSV files.

### Local Power BI report

Install Microsoft Power BI Desktop, open **Transform data**, paste `DataFolder.m`, set it to the local `data` path, then add `ReadCsvFile.m` and each of the fourteen typed queries as separate named queries. Disable loading of the loader function. Close and apply; create the documented model relationships; paste the DAX library; follow the page-by-page visual specification. Reconcile all KPIs before saving the real report as `Data_Center_Infrastructure_Management.pbix`. Only take the seven genuine Power BI page screenshots after each page is built and validated.

## Validation results

The executed Windows Excel build and data validation check:

- 15 labelled CSVs (14 model tables plus a manifest), unique keys, non-missing required values and valid dependency references;
- 63 schedule IDs, chronological planned/actual dates and non-overlapping planned predecessor end/start;
- a reconciled INR 400,000,000 plan, and the documented actual/commitment/future-forecast rules;
- probability/impact risk arithmetic and severity thresholds;
- two 100-rack AZ plans and a 1,200 kW total design load;
- `Operational ≤ Commissioned ≤ Installed ≤ Planned`, with usable capacity independently capped by commissioned racks and both power and cooling;
- the thirteen requested Excel tabs, ten native Excel tables, two native Excel charts, dropdowns, three PivotTables and three slicers; and
- recalculated Excel KPI values that match the CSV-level calculations.

The Power BI model/DAX have not been executed or visually validated in Power BI Desktop here. They are implementation inputs—not a claim of a completed PBIX. Run the documented desktop checks after creating the report.

## Verified sample findings at 31-Mar-2027

Excel calculates **54.1% average task completion**, **₹40.00 crore planned**, **₹20.88 crore actual spend**, **₹42.48 crore forecast final cost** and **−₹2.48 crore favourable-variance convention** (an unfavourable overspend). The simulated snapshot contains 8 currently delayed/incomplete tasks, 12 open High/Critical risks, 2 completed milestones, 42 installed racks, 23 commissioned racks and 17 operational racks. Rack-ready usable capacity is 23, constrained by commissioning/power/cooling readiness. These are reproducibly validated **fictional scenario outputs**; they are not facility operating results.

## Limitations and future improvements

- A genuine PBIX, Power BI rendering, report-page screenshots and visual cross-filter test require Power BI Desktop and remain uncompleted.
- The deterministic forecast uses a classroom 108% factor rather than cost-to-complete evidence, earned value or a probabilistic cost model.
- Department/month financial allocation has no AZ-level split.
- The Excel Gantt uses weekly periods; programme critical-path or daily control would require additional planning logic.
- Active date roles are simplified to one per fact; simultaneous planned/actual date slicing requires role-playing date dimensions.
- Dataset updates are local CSV/Excel edits, not live telemetry or a controlled project-information system.

Future extensions may add probability-weighted scenarios, critical-path analysis, evidence-controlled acceptance gates, actual supplier lead-time distributions, audit trails and role-level access after requirements are defined.
