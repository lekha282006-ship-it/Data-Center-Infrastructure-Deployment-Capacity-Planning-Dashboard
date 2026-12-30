# Power BI Desktop implementation guide

## Current status and prerequisites

Power BI Desktop is **not installed** in the environment used to generate and validate this repository. Consequently no `.pbix`, completed Power BI report screenshot, or Power BI rendering test is supplied. The repository includes fourteen executable, explicitly typed Power Query M table queries, their shared CSV loader, the complete DAX library, verified source data, exact relationships, seven page specifications and the reconciliation checklist. Create the PBIX and its genuine screenshots locally after installing Power BI Desktop.

Use the runnable-per-query instructions in `PowerQuery/README.md`. Do not paste the complete data folder as one loosely typed, auto-detected table. Preserve CSV `Data Classification` columns; do not import `dataset_manifest.csv` as a fact table.

## 1. Load and type the data

Create the `DataFolder`, `ReadCsvFile` and fourteen table queries from `PowerQuery/`. Set `DataFolder` to the full local repository `data` path; `ReadCsvFile` is a disabled-load helper; enable load for each model table. The scripts remove a possible UTF-8 BOM from the first heading and set dates, counts, decimal amounts, ratios, FTE, IDs and labels to explicit types. `Project Parameters[Value]` deliberately remains text because each row has different units. Select **Close & Apply**.

## 2. Build the semantic model

Create the single-direction, one-to-many relationships listed in [`DATA_MODEL_RELATIONSHIPS.md`](DATA_MODEL_RELATIONSHIPS.md) and shown in [`../docs/data_model.svg`](../docs/data_model.svg). `Date Dimension[Date]` is marked as the model's date table. Use **Manage relationships** and disable auto-detected fact-to-fact relationships.

Use `Availability Zone Dimension[Availability Zone]` and `Department Dimension[Department]` for shared slicers. Department filters schedule, finance, team resources, issues, test and risk-owner data. Availability Zone filters zoned facility facts, but not budgets or resources where the CSV has no AZ allocation. `Project Schedule[Project Phase]` filters schedule visuals only. There is no shared status key across tasks, purchase orders, issues and tests: use an appropriately named page/fact status slicer rather than imply that unrelated statuses cross-filter each other. Keep all relationships one way from dimension to fact.

For financial trend visuals, use `Date Dimension[Year-Month]` and sort it by `Date Dimension[Month Number]` (or add a numeric Year-Month sort key in the model). Budget is department-month grain: only the first date of each month exists as a budget key. A **year/month slicer** correctly selects month-start rows; a daily date slicer is not a day-level spend axis. Other fact tables use the one documented active date role. Use separate role-playing date dimensions if the report needs simultaneous actual/baseline/forecast date slicers.

## 3. Add measures

Open `measures.dax`. Create each named item using **Modeling > New measure**; copy its formula after `:=` and before the next measure name. Format percentage results as Percentage, `Reporting Date` as a date, variance as INR and date differences as whole calendar days. `DIVIDE` uses explicit safe defaults. The source schedule is already a snapshot at **31-Mar-2027**. Do not substitute `TODAY()`. The future-month 108%-of-plan cost estimate is a scenario assumption, not a formal estimate at completion.

`Procurement Delivery Performance` counts fully delivered, on-time purchase orders whose expected dates are due by the fixed reporting date; not-yet-due orders do not artificially dilute performance. The Gantt bar measures compare each selected week with planned dates or actual dates (for work still in progress, actual duration ends at the reporting cut-off). Use the companion `Planned Gantt Color` and `Actual Gantt Color` field-value measures for cell background formatting.

## 4. Configure the seven report pages

Use **Format page > Canvas settings > 16:9** on all seven tabs. Use a white/light-grey background, navy `#17365D` headings, restrained green/amber/red health status and a small **SIMULATED SCENARIO | data through 31-Mar-2027** label in every page header. Prefer native Power BI cards, tables, clustered columns and matrices; the instructions do not require downloading an uncertified AppSource visual.

| Page | Suggested layout and exact field wells |
|---|---|
| **1. Executive Overview** | Top: Cards for `[Overall Project Completion]`, `[Total Planned Budget]`, `[Actual Expenditure (reporting date)]`, `[Budget Variance]`, `[Delayed Tasks]`, `[High-Severity Risks]`, `[Operational Rack Capacity]`, `[Forecast Handover Date]`. Middle: clustered column — `Availability Zone` / `Operational Rack Capacity` and `Usable Rack Capacity`. Bottom: a milestone table with `Availability Zone`, `Milestone`, `Baseline Date`, `Forecast Date`, `Actual Date`, `Milestone Status`; red-format positive variance. Page slicers: AZ and Department; use Year-Month only on visuals that support its date role. |
| **2. Schedule Management** | Matrix rows: Schedule `Project Phase`, `Task Name`, `Task ID`; columns: `Date Dimension[Week Commencing]`; values: `[Planned Gantt Bar]`, `[Actual Gantt Bar]`. For each value use **Conditional formatting > Background color > Format by: Field value**, choosing its corresponding Gantt Color measure; set custom display format `;;;`, turn off subtotals, keep column headers chronological and sort week by date. Add a phase-progress bar using Task `Project Phase` and `[Overall Project Completion]`; a table with task, AZ, department, priority, forecast finish, variance and owner; and an upcoming milestone table. Slicers: AZ, department, phase, `Task Status`; week slicers act on the timeline. |
| **3. Financial Management** | Monthly clustered columns: `Date Dimension[Year-Month]`, `[Total Planned Budget]`, `[Total Actual Expenditure]`. Department clustered bar: `Department Dimension[Department]`, `[Total Planned Budget]`, `[Total Actual Expenditure]`, `[Forecast Final Cost]`. Cards: `[Budget Utilization]`, `[Forecast Final Cost]`, `[Budget Variance]`, `[Actual Expenditure (reporting date)]`. Keep actual and forecast labels distinct; months after March have zero actuals. Slicers: Year-Month and Department; do not add an AZ slicer to this page. |
| **4. Capacity Planning** | Clustered columns with `Availability Zone` and the installed, commissioned, operational and usable rack measures; a demand-vs-usable clustered column; power-utilization card and AZ table with planned capacity, operational/usable racks, kW capacity, `[Need-By Date]`, `[Forecast Handover Date]`, `[Need-By Variance (Days)]`. Slicer: AZ. Never use installed racks as operational supply. |
| **5. Risk and Issue Management** | Heatmap **Matrix**: Risk `Probability (1-5)` rows (1–5), `Impact (1-5)` columns (1–5), `[Risk Heatmap Count]` values; add conditional background-color scale to count. A separate severity bar uses `Severity` and distinct risk count; an open risk detail table includes description, probability, impact, severity, owner department, mitigation, status and target date. Add cards `[Overdue Open Risk Actions]`, `[Open Issues]`, `[Overdue Open Issues]`; issue bar uses `Responsible Team`, issue ID count and priority. Use separate risk-owner-department and risk/issue-status slicers. No AZ is supplied on risk rows: an AZ slicer cross-filters the zone-specific issue visuals, while risk cards/heatmap remain program-wide. |
| **6. Procurement and Resource Management** | PO clustered bar compares ordered vs delivered quantities by supplier/equipment; status column uses PO `Delivery Status`; table shows PO ID, supplier, equipment, quantities, expected/actual date and delay. Cards: `[Procurement POs Due by Reporting Date]`, `[Procurement Delivery Performance]`. Resource clustered bar uses Department, planned allocation, actual allocation and capacity; cards `[Resource Utilization]` and `[Resource Shortage (FTE)]`. AZ/department slicers only affect tables with those relationships; clearly label the uncategorized supplier counts. |
| **7. Commissioning and Handover** | Cards: `[Testing Completion Percentage]`, `[Testing Pass Percentage]`, `[Commissioned Rack Capacity]`, `[Handover Readiness]`, `[Forecast Handover Date]`. A matrix has `Availability Zone`, `Test or Readiness Check`, `Test Status`, `Evidence Reference`; conditionally color passed/failed/in-progress. A milestone baseline/forecast/actual table uses `[On-Time Milestone Percentage]` and date variance. Slicers: AZ, responsible department, test status and planned-test month. Explain handover readiness as a weighted scenario indicator—not approval. |

Keep phase, date and status slicers on pages where their model relationship applies; do not enable bidirectional cross-filtering to make unrelated facts react. In **Format > Edit interactions**, verify every slicer and chart cross-filters its related page visuals; use the filter icon where exclusion is not intended. On risk and issue pages, keep record-level details in a table for selection-driven investigation.

## 5. Check the imported measures against Excel

At the unfiltered, fixed 31-March-2027 snapshot the supplied workbook/CSV data must reconcile to:

| Reconciliation check | Expected value |
|---|---:|
| Task IDs / distinct tasks | 63 |
| Average task completion | 54.095238% (about 54.1%) |
| Planned budget | INR 400,000,000 (₹40.00 crore) |
| Actual expenditure through reporting date | INR 208,800,000 (₹20.88 crore) |
| Forecast final cost | INR 424,800,000 (₹42.48 crore; simulated 108% forecast convention) |
| Budget variance (planned − forecast) | INR −24,800,000 (−₹2.48 crore) |
| Currently delayed/incomplete task labels | 8 |
| Open High/Critical risks | 12 |
| Milestones completed | 2 of 14 |
| Operational / usable racks | 17 / 23 |
| Installed / commissioned racks | 42 / 23 |
| Failed/passed executed checks | 2 failed; 3 passed |

The completed milestone dates are both later than their baseline dates; on-time milestone percentage is **0%**. A page-specific date, zone or department filter changes the appropriate fact only. Risk and procurement supplier relationships do not supply a real supplier dimension. Compare the reporting-date measure with the Excel Overview; do not sum row percentages or join facts to reproduce totals.

## 6. Save and produce authentic report screenshots

After creating the model and all seven pages, save the real Power BI report as `Data_Center_Infrastructure_Management.pbix` in the repository root. Refresh it from the delivered CSVs, save, close and reopen it, verify every page and slicer after reopen, and rerun the reconciliation table above.

Create `screenshots/powerbi/` and export/capture one genuine Power BI Desktop image for each of the seven saved pages, plus the Excel `Executive Dashboard` screenshot. Verify every image displays its page title, simulated-data label and actual report canvas before committing. The existing `screenshots/01-project-overview.png`, `02-executive-dashboard.png` and `03-gantt-chart.png` are genuine **Excel** images only; they must not be relabelled as Power BI screenshots.
