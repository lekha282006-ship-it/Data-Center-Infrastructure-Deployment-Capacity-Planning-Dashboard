# Power BI build guide (Power BI Desktop)

**Power BI Desktop is not installed in the generation environment.** No `.pbix` file has been fabricated. This guide uses the real CSV files in `..\data\` and the complete measures in `measures.dax`.

## 1. Import the CSV files

In Power BI Desktop, choose **Home > Get data > Text/CSV** and load the files in `..\data\`. Alternatively choose **Get data > Folder**, select the `data` folder, choose **Combine & Transform**, and create one named query per file. The recommended model table names and source filenames are:

| Model table | CSV |
|---|---|
| Project Schedule | `project_schedule.csv` |
| Budget Tracker | `budget_tracker.csv` |
| Resource Tracker | `resource_tracker.csv` |
| Risk Register | `risk_register.csv` |
| Procurement Tracker | `procurement_tracker.csv` |
| Capacity Planning | `capacity_planning.csv` |
| Milestone Tracker | `milestone_tracker.csv` |
| Issue and Escalation Log | `issue_log.csv` |
| Testing and Commissioning | `testing_commissioning.csv` |
| Correction of Errors | `correction_of_errors.csv` |
| Date Dimension | `date_dimension.csv` |
| Availability Zone Dimension | `availability_zone_dimension.csv` |
| Department Dimension | `department_dimension.csv` |
| Project Parameters | `project_parameters.csv` |

CSV dates use ISO `YYYY-MM-DD` text. In Power Query, promote headers and explicitly set dates to **Date** using the `English (United States)` locale. Set amounts to **Fixed decimal number** or **Decimal number**, IDs and labels to **Text**, counts to **Whole number**, and percentage values to **Decimal number**. The `Completion Percentage` and `%` source fields are stored as decimals: `0.25` means `25%`. In Model view, set their display format to Percentage. The `Project Parameters[Value]` field intentionally remains Text because the rows contain different units; parse it only in a separate typed parameter query if needed.

## 2. Apply folder-based Power Query

For a repeatable refresh, use this template in **Transform data > New Source > Blank Query > Advanced Editor**. Replace the folder path with the full local path to the delivered `data` folder. Duplicate the query per file and change the filename and query name. Keep the output named table queries listed above.

```powerquery
(FileName as text) as table =>
let
    Source = Csv.Document(
        File.Contents(DataFolder & "\" & FileName),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    CleanHeadings = Table.TransformColumnNames(
        Headers,
        each Text.Trim(Text.Clean(_))
    )
in
    CleanHeadings
```

Create a query named `DataFolder` with the path text, for example `C:\Portfolio\Data Center Infrastructure Deployment Capacity Planning Dashboard\data`. For each table, invoke `ReadCsv("project_schedule.csv")`. Power Query steps apply consistently at every refresh, so new CSV rows require no manual copy-and-paste. Set each query's types in **Applied Steps** after the import. Do not load an untyped helper function into the model.

If refreshing from the Excel workbook instead of the CSV folder, use **Get Data > Excel workbook**, select the named Excel tables, and use the same clean headings and data types. CSVs are easier for an interview demonstration because the source tables are explicit.

## 3. Add the reporting date and date table

The supplied `Date Dimension.csv` has one unique row per calendar day and a complete 2027 calendar. In Model view, select it and choose **Table tools > Mark as date table > Date**. Use the fixed report cut-off **31 March 2027** in the provided historical KPIs; do not replace it with `TODAY()`. A displayed visual may still use calendar slicers for user exploration.

## 4. Create the relationships

Create only the one-to-many, single-direction relationships in `DATA_MODEL_RELATIONSHIPS.md`. Dimension keys must be on the `1` side; fact-table foreign keys on the `*` side. Set cross-filter direction to **Single** from each dimension to each fact. Do not make fact-to-fact relationships and do not enable bidirectional filtering to solve a duplicated-count problem. The project-parameter table is intentionally disconnected.

The single active date role per fact is an intentional simplicity trade-off. Other dates on a fact row (actual, forecast or resolution) are not separately connected. If a report needs to slice two date roles at the same time, duplicate the date query in Power Query as a role-playing dimension such as `Actual Date Dimension`, relate the duplicate to that one date column, and label the slicer clearly.

## 5. Install measures and check units

Open `measures.dax`, create each measure through **Modeling > New measure**, and paste its expression (omit a following measure's heading). Percentages are decimal ratios formatted as Percentage; date differences are calendar days; budget values are INR. Budget variance is **planned minus forecast**: negative means projected overspend. Procurement delivery performance counts a purchase order only when its full ordered quantity arrived on time. Resource utilization is total allocated FTE divided by total available FTE. Capacity utilization is operational racks divided by usable rack-ready racks, not installed racks divided by target racks.

For an auditable reporting cut-off, the schedule source is already a point-in-time snapshot with completion and forecast fields as of 31 March 2027. The budget tracker contains planned allocations for January–June but actual spend only through March; a historical-spend measure must filter the Budget tracker's active Month relationship through `31 March 2027`.

## 6. Build the seven report pages

Apply a white or light-grey canvas, navy titles (`#17365D`), green healthy indicators, amber warnings and red critical status. Keep the project label **SYNTHETIC SIMULATION** visible in each page header. Start with a consistent 16:9 canvas, one title row, three to five KPI cards and uncluttered visuals. Add slicers for Availability Zone, Department, Project Phase, calendar date and status where applicable. Use the zone and department dimensions for slicers, never copied fact-table labels.

1. **Executive Overview:** KPI cards for completion, planned/actual spend, variance, completed milestones, late tasks, open high/critical risks, operational racks and handover date. Add zone and reporting-date slicers; list late milestones and decisions.
2. **Schedule Management:** Install a vetted Gantt custom visual from AppSource or use a built-in matrix with weeks as columns and phase/task as rows. Add planned/actual completion by department, a late-task table and upcoming milestones. The Excel Gantt in the workbook provides a ready reference if the Gantt custom visual is unavailable.
3. **Financial Management:** Clustered columns for planned versus actual spend by month, a department cost bar chart, budget-utilization card and forecast-final-cost card. Explain that actuals are deliberately blank/zero after the March reporting date.
4. **Capacity Planning:** Clustered columns for planned, installed, commissioned and operational rack counts by zone; cards for usable racks and capacity utilization; a demand/usable-capacity comparison; power utilization and need-by versus forecast-handover dates. Do not present installed racks as operational capacity.
5. **Risk and Issue Management:** Probability-versus-impact matrix using Probability and Impact as coordinates and Risk Score as color/size, severity distribution, open-risk table with overdue actions, and issue counts by team/priority.
6. **Procurement and Resources:** Purchase-order delivery status, delivered quantity versus order quantity, supplier-level on-time performance, late-order table, team utilization and shortages.
7. **Commissioning and Handover:** Test completion and tested pass-rate cards, passed/failed matrix by zone and check type, commissioning readiness, operational capacity, handover-readiness indicator and milestone baseline/forecast dates.

To configure a table visual, add fields from the relevant fact table and dimension. Use measures rather than summing row percentages. Disable subtotals on ID-heavy tables. Enable drill-through from a risk or issue to a detail page with its description, owner, due date and mitigation/action.

## 7. Validate and publish locally

Compare the total planned budget to ₹40 crore, task count to 63, task IDs to 63 distinct values, risk count to 22 and milestone count to 14. Verify installed racks are not fewer than commissioned racks, commissioned racks are not fewer than operational racks, and usable capacity is constrained by commissioned racks, available power and cooling. Reconcile workbook dashboard totals with Power BI. Save as `Data_Center_Infrastructure_Management.pbix` **only after creating and saving a real report in Power BI Desktop**. Power BI Desktop must be installed on your own Windows device to create that native file.
