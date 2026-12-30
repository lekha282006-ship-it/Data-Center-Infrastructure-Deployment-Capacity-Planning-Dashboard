# Power Query source scripts

These are executable Power Query M scripts for all **14** model tables, with explicit, per-column date/numeric/text types. They read the repository's UTF-8, BOM-labelled CSVs and remove any residual UTF-8 BOM from a promoted header. `dataset_manifest.csv` is documentation and is deliberately not loaded as a fact table.

## Import and configure

1. In Power BI Desktop open **Home > Transform data > Transform data**.
2. For each `.m` file below, choose **Home > New Source > Blank Query > Advanced Editor**; paste the file content and rename the query to the filename stem. Each `.m` file is a **separate named Power Query**, not an all-in-one M program.
3. First create the `DataFolder` query using `DataFolder.m`; replace `C:\Portfolio\Data Center Infrastructure Deployment Capacity Planning Dashboard\data` with the full path to your local `data` directory. Keep this one path ending in `\data`.
4. Create `ReadCsvFile` using `ReadCsvFile.m`; set **Enable load** off for this helper function.
5. Create the remaining 14 named table queries using their matching `.m` files. Keep **Enable load** on for these model tables.
6. Select **Close & Apply**. Column types are explicit in each query: IDs/descriptions/statuses are text; dates are Date; counts are whole numbers; spend, decimal completion/ratios and FTE are numbers. Format `%` columns as Percentage in Model view so `0.25` displays as 25%. Display monetary measures in INR.
7. Create the relationships in `../DATA_MODEL_RELATIONSHIPS.md`; the scripts load no auto-generated relationships.

## Query files

| Power BI query name | M script |
|---|---|
| DataFolder | `DataFolder.m` (configure once) |
| ReadCsvFile | `ReadCsvFile.m` (disable load) |
| Project Schedule | `Project_Schedule.m` |
| Budget Tracker | `Budget_Tracker.m` |
| Resource Tracker | `Resource_Tracker.m` |
| Risk Register | `Risk_Register.m` |
| Procurement Tracker | `Procurement_Tracker.m` |
| Capacity Planning | `Capacity_Planning.m` |
| Milestone Tracker | `Milestone_Tracker.m` |
| Issue and Escalation Log | `Issue_and_Escalation_Log.m` |
| Testing and Commissioning | `Testing_and_Commissioning.m` |
| Correction of Errors | `Correction_of_Errors.m` |
| Date Dimension | `Date_Dimension.m` |
| Availability Zone Dimension | `Availability_Zone_Dimension.m` |
| Department Dimension | `Department_Dimension.m` |
| Project Parameters | `Project_Parameters.m` |

`DataFolder.m` contains a generic example path; replace it locally with the repository `data` path before refresh. Do not commit a personal machine path. Because budget rows are monthly and use the first day of each month, use `Date Dimension[Year-Month]` for financial time slicing. A daily date selection filters rows through their month-start key, not as if the source were a daily transaction table.
